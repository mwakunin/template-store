import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { eq } from "drizzle-orm";
import { migrate } from "drizzle-orm/node-postgres/migrator";
import { afterAll, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { GET as download } from "@/app/api/download/[token]/route";
import { POST as callback } from "@/app/api/mpesa/callback/[secret]/route";
import { POST as startOrder } from "@/app/api/orders/route";
import { fileName, getProduct } from "./catalog";
import { closeDb, db } from "./db";
import { orders, payments } from "./db/schema";
import * as client from "./mpesa/client";
import { claimPayment, confirmByHand, createOrder, findOrder, orderState, resendLinks, sendPrompt, sweep, takeDownload } from "./orders";

const mail = vi.hoisted(() => ({ sendDownloadLinks: vi.fn(async () => {}), tellOwner: vi.fn(async () => {}) }));
vi.mock("./email", () => mail);

const paid = getProduct("monthly-books")!;
const free = getProduct("daily-cashbook")!;
const PHONE = "254712345678";
let ids = 0;
const prompt = vi.fn(async () => ({ checkoutRequestId: `ws_${++ids}` }));
const query = vi.fn(async (): Promise<client.Outcome> => ({ state: "unknown" }));

beforeAll(async () => {
  if (!process.env.DATABASE_URL?.includes("test")) throw new Error("These tests empty the database, so they only run on a test one");
  await migrate(db(), { migrationsFolder: "drizzle" });
  const dir = mkdtempSync(path.join(tmpdir(), "templates-"));
  for (const p of [paid, free]) writeFileSync(path.join(dir, fileName(p)), `file for ${p.slug}`);
  process.env.TEMPLATES_DIR = dir;
});
beforeEach(async () => {
  await db().delete(payments);
  await db().delete(orders);
  vi.clearAllMocks();
  query.mockResolvedValue({ state: "unknown" });
  vi.spyOn(client, "mpesa").mockReturnValue({ prompt, query });
});
afterAll(closeDb);

const order = (product = paid, visitor = "v") => createOrder({ product, email: "Jane@Example.com", phone: null, wantsNews: false, visitor });
const paymentOf = async (orderId: string) => (await db().select().from(payments).where(eq(payments.orderId, orderId)))[0];
const ageBy = (ms: number) => ({ createdAt: new Date(Date.now() - ms) });
const params = <T extends object>(p: T) => ({ params: Promise.resolve(p) });

function safaricom(id: string, code: number, extra: { amount?: number; receipt?: string; secret?: string } = {}) {
  const Item = [{ Name: "Amount", Value: extra.amount ?? 999 }, { Name: "MpesaReceiptNumber", Value: extra.receipt ?? "TLU4AB12CD" }, { Name: "Balance" }];
  return callback(new Request("http://x", {
    method: "POST",
    body: JSON.stringify({ Body: { stkCallback: { CheckoutRequestID: id, ResultCode: code, ResultDesc: "", ...(code === 0 ? { CallbackMetadata: { Item } } : {}) } } }),
  }), params({ secret: extra.secret ?? "test-callback-secret" }));
}
async function prompted() {
  const o = await order();
  await sendPrompt(o, PHONE);
  return { o, id: (await paymentOf(o.id)).checkoutRequestId! };
}

test("a free template is ready at once, with no payment", async () => {
  const o = await order(free);
  expect(o).toMatchObject({ status: "paid", downloadsLeft: 5, email: "jane@example.com" });
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
  const res = await download(new Request("http://x"), params({ token: o.token }));
  expect(res.status).toBe(200);
  expect(res.headers.get("content-disposition")).toContain("daily-cashbook-v1.0.xlsx");
  expect(await res.text()).toBe("file for daily-cashbook");
});

test("nobody is asked to pay for a file the store doesn't have", async () => {
  const o = await order();
  const file = path.join(process.env.TEMPLATES_DIR!, fileName(paid));
  rmSync(file);
  try {
    const res = await startOrder(new Request("http://x", { method: "POST", body: JSON.stringify({ slug: paid.slug, email: "jane@example.com", phone: "0712345678" }) }));
    expect(res.status).toBe(503);
    await expect(sendPrompt(o, PHONE)).rejects.toThrow("can't take payment");
  } finally { writeFileSync(file, `file for ${paid.slug}`); }
  expect(await db().select().from(orders)).toHaveLength(1);
  expect(prompt).not.toHaveBeenCalled();
});

test("a paid template opens only after Safaricom confirms, for the catalogue's price", async () => {
  const { o, id } = await prompted();
  expect(prompt).toHaveBeenCalledWith(expect.objectContaining({ phone: PHONE, amountCents: 99_900 }));
  expect((await download(new Request("http://x"), params({ token: o.token }))).status).toBe(402);
  expect((await safaricom(id, 0)).status).toBe(200);
  expect(await orderState(o.token)).toMatchObject({ state: "paid", order: { mpesaReceipt: "TLU4AB12CD", downloadsLeft: 5 } });
  expect((await download(new Request("http://x"), params({ token: o.token }))).status).toBe(200);
});

test("a repeated callback changes nothing", async () => {
  const { o, id } = await prompted();
  await safaricom(id, 0);
  await takeDownload(o.token);
  await safaricom(id, 0);
  await safaricom(id, 1032);
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", downloadsLeft: 4 });
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
  expect(mail.tellOwner).not.toHaveBeenCalled();
});

test("forged callbacks release nothing", async () => {
  const { o, id } = await prompted();
  expect((await safaricom(id, 0, { secret: "test-callback-secreT" })).status).toBe(404);
  await safaricom("ws_made_up", 0);
  await safaricom(id, 0, { amount: 1 });
  expect(await findOrder(o.token)).toMatchObject({ status: "pending" });
  expect(mail.tellOwner).toHaveBeenCalledOnce();
});

test("money that arrives after we gave up still opens the order", async () => {
  const { o, id } = await prompted();
  await safaricom(id, 1037);
  expect(await orderState(o.token)).toMatchObject({ state: "failed" });
  await safaricom(id, 0);
  expect(await orderState(o.token)).toMatchObject({ state: "paid" });
});

test("a lost callback is found by asking, and the receipt is added when it comes", async () => {
  const { o, id } = await prompted();
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  await db().update(payments).set(ageBy(3 * 60_000));
  expect(await sweep()).toEqual({ checked: 1, stillPending: 0 });
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: null });
  await safaricom(id, 0);
  expect(await findOrder(o.token)).toMatchObject({ mpesaReceipt: "TLU4AB12CD" });
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
});

test("Safaricom being down leaves a payment pending, not failed", async () => {
  const { o } = await prompted();
  query.mockRejectedValue(new Error("timeout"));
  expect(await orderState(o.token, -1)).toMatchObject({ state: "waiting" });
});

test("two taps send one prompt", async () => {
  const o = await order();
  const results = await Promise.allSettled([sendPrompt(o, PHONE), sendPrompt(o, PHONE)]);
  expect(results.map((r) => r.status).sort()).toEqual(["fulfilled", "rejected"]);
  expect(prompt).toHaveBeenCalledOnce();
});

test("a buyer who pays two prompts gets the file and the owner hears of it", async () => {
  const { o, id } = await prompted();
  await db().update(payments).set(ageBy(2 * 60_000));
  await sendPrompt(o, PHONE);
  const second = (await db().select().from(payments).where(eq(payments.status, "pending"))).find((p) => p.checkoutRequestId !== id)!;
  await safaricom(id, 0);
  await safaricom(second.checkoutRequestId!, 0, { receipt: "TLU4ZZ99ZZ" });
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: "TLU4AB12CD" });
  expect(mail.tellOwner).toHaveBeenCalledWith("A buyer paid twice", expect.stringContaining("TLU4ZZ99ZZ"));
});

test("a phone gets at most three prompts in ten minutes, across orders", async () => {
  for (let i = 0; i < 3; i++) await sendPrompt(await order(paid, `v${i}`), PHONE);
  await expect(sendPrompt(await order(paid, "v4"), PHONE)).rejects.toThrow("several prompts");
});

test("a prompt Safaricom refuses can be tried again at once", async () => {
  const o = await order();
  prompt.mockRejectedValueOnce(new Error("down"));
  await expect(sendPrompt(o, PHONE)).rejects.toThrow("could not send");
  await sendPrompt(o, PHONE);
  expect(prompt).toHaveBeenCalledTimes(2);
});

test("the last download can't be used twice at the same moment", async () => {
  const o = await order(free);
  await db().update(orders).set({ downloadsLeft: 1 });
  const results = await Promise.allSettled([takeDownload(o.token), takeDownload(o.token), takeDownload(o.token)]);
  expect(results.filter((r) => r.status === "fulfilled")).toHaveLength(1);
});

test("an old link stops working and a new one can be asked for", async () => {
  const o = await order(free);
  await db().update(orders).set({ linkExpiresAt: new Date(Date.now() - 1), downloadsLeft: 0 });
  await expect(takeDownload(o.token)).rejects.toThrow("run out");
  mail.sendDownloadLinks.mockClear();
  await resendLinks("JANE@example.com ");
  await takeDownload(o.token);
  await resendLinks("jane@example.com");
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
  await resendLinks("nobody@example.com");
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
});

test("resending never opens an unpaid order", async () => {
  const o = await order();
  await resendLinks("jane@example.com");
  await expect(takeDownload(o.token)).rejects.toThrow("not been paid");
});

test("a typed code opens nothing until the owner confirms it, and works once", async () => {
  const [a, b] = [await order(), await order()];
  await expect(claimPayment(a.token, "hello")).rejects.toThrow("10 letters");
  await claimPayment(a.token, "tlu4ab12cd");
  expect(await findOrder(a.token)).toMatchObject({ status: "pending", claimedCode: "TLU4AB12CD" });
  expect(await confirmByHand(a.number, "TLU4AB12CD")).toMatchObject({ status: "paid" });
  await expect(confirmByHand(b.number, "TLU4AB12CD")).rejects.toThrow("already used");
});

test("the order route ignores a price sent by the browser and checks what was typed", async () => {
  const send = (body: object) => startOrder(new Request("http://x", { method: "POST", body: JSON.stringify(body) }));
  expect((await send({ slug: "monthly-books", email: "a@b.co", phone: "123" })).status).toBe(400);
  expect((await send({ slug: "monthly-books", email: "nope", phone: "0712345678" })).status).toBe(400);
  expect((await send({ slug: "nothing", email: "a@b.co" })).status).toBe(404);
  const res = await send({ slug: "monthly-books", email: "a@b.co", phone: "0712 345 678", priceCents: 0, amountCents: 100 });
  expect(res.status).toBe(201);
  expect(await findOrder((await res.json()).token)).toMatchObject({ amountCents: 99_900, status: "pending", phone: PHONE });
});

test("one visitor can't flood the store with orders", async () => {
  for (let i = 0; i < 10; i++) await order(free, "same");
  await expect(order(free, "same")).rejects.toThrow("Too many orders");
});
