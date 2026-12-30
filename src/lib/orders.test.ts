import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { eq } from "drizzle-orm";
import { migrate } from "drizzle-orm/node-postgres/migrator";
import { afterAll, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { GET as download } from "@/app/api/download/[token]/route";
import { POST as callback } from "@/app/api/mpesa/callback/[secret]/[payment]/route";
import { POST as startOrder } from "@/app/api/orders/route";
import { GET as orderStatus } from "@/app/api/orders/[token]/route";
import { fileName, getProduct } from "./catalog";
import { closeDb, db } from "./db";
import { orders, payments } from "./db/schema";
import { versionFor } from "./files";
import * as client from "./mpesa/client";
import { claimPayment, confirmByHand, createOrder, findOrder, orderState, resendLinks, sendPrompt, sweep, takeDownload } from "./orders";

const mail = vi.hoisted(() => ({ sendDownloadLinks: vi.fn(async () => true), tellOwner: vi.fn(async () => {}) }));
vi.mock("./email", () => mail);

const paid = getProduct("monthly-books")!;
const free = getProduct("daily-cashbook")!;
const PHONE = "254712345678";
let ids = 0;
const prompt = vi.fn(async () => ({ checkoutRequestId: `ws_${++ids}` }));
const query = vi.fn(async (): Promise<client.Outcome> => ({ state: "unknown" }));

beforeAll(async () => {
  if (new URL(process.env.DATABASE_URL!).pathname !== "/store_test") throw new Error("These tests empty the database, so they only run on store_test");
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
const ago = (ms: number) => new Date(Date.now() - ms);
const ageBy = (ms: number) => ({ createdAt: ago(ms) });
const params = <T extends object>(p: T) => ({ params: Promise.resolve(p) });

async function safaricom(id: string, code: number, extra: { amount?: number; receipt?: string; secret?: string; payment?: string } = {}) {
  const payment = extra.payment ?? (await db().select().from(payments).where(eq(payments.checkoutRequestId, id)))[0].id;
  const Item = [{ Name: "Amount", Value: extra.amount ?? 999 }, { Name: "MpesaReceiptNumber", Value: extra.receipt ?? "TLU4AB12CD" }, { Name: "Balance" }];
  return callback(new Request("http://x", {
    method: "POST",
    body: JSON.stringify({ Body: { stkCallback: { CheckoutRequestID: id, ResultCode: code, ResultDesc: "", ...(code === 0 ? { CallbackMetadata: { Item } } : {}) } } }),
  }), params({ secret: extra.secret ?? "test-callback-secret", payment }));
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
  const { id: payment } = await paymentOf(o.id);
  await safaricom("ws_made_up", 0, { payment });
  await safaricom(id, 0, { payment: "not-an-id" });
  await safaricom(id, 0, { payment: crypto.randomUUID() });
  expect(await findOrder(o.token)).toMatchObject({ status: "pending" });
  expect(mail.tellOwner).not.toHaveBeenCalled();
});

test("a wrong amount stays unreleased when we ask again, until the right one comes", async () => {
  const { o, id } = await prompted();
  await safaricom(id, 0, { amount: 1 });
  await safaricom(id, 0, { amount: 1 });
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  expect(await orderState(o.token, -1)).toMatchObject({ state: "waiting" });
  await db().update(payments).set(ageBy(3 * 60_000));
  expect(await sweep()).toEqual({ checked: 0, stillPending: 1 });
  expect(await findOrder(o.token)).toMatchObject({ status: "pending", mpesaReceipt: null });
  expect(mail.tellOwner).toHaveBeenCalledOnce();
  await safaricom(id, 0);
  expect(await findOrder(o.token)).toMatchObject({ status: "paid" });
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

test("a success we failed to save is not acknowledged, and is found by asking, even after a failure", async () => {
  const { o, id } = await prompted();
  await safaricom(id, 1037);
  const { id: payment } = await paymentOf(o.id);
  const broken = vi.spyOn(db(), "transaction").mockRejectedValueOnce(new Error("database is down"));
  expect((await safaricom(id, 0, { payment })).status).toBe(500);
  broken.mockRestore();
  expect(await findOrder(o.token)).toMatchObject({ status: "pending" });

  expect(await sweep()).toEqual({ checked: 1, stillPending: 0 }); // still "unknown"
  expect((await sweep()).checked).toBe(0); // not again within the hour
  await db().update(payments).set({ checkedAt: ago(61 * 60_000) });
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  await sweep();
  expect(await findOrder(o.token)).toMatchObject({ status: "paid" });
});

test("payments that stay unclear don't keep the sweep from the rest", async () => {
  const o = await order();
  const row = (n: number) => ({ orderId: o.id, phone: PHONE, amountCents: 99_900, checkoutRequestId: `old_${n}`, ...ageBy(60 * 60_000 - n * 1_000) });
  await db().insert(payments).values(Array.from({ length: 51 }, (_, n) => row(n)));
  await sweep();
  expect(query).not.toHaveBeenCalledWith("old_50");
  await sweep();
  expect(query).toHaveBeenCalledWith("old_50");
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

test("money the owner confirmed first is not called a second payment when Safaricom's news comes", async () => {
  const { o, id } = await prompted();
  await confirmByHand(o.number, "TLU4AB12CD");
  await safaricom(id, 0);
  await safaricom(id, 0);
  expect(mail.tellOwner).not.toHaveBeenCalled();
  expect(await paymentOf(o.id)).toMatchObject({ status: "paid", mpesaReceipt: "TLU4AB12CD" });
});

test("with no receipt to compare, the owner is asked to check, not to refund", async () => {
  const { o, id } = await prompted();
  await confirmByHand(o.number, "TLU4AB12CD");
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  await db().update(payments).set(ageBy(3 * 60_000));
  await sweep();
  expect(mail.tellOwner).toHaveBeenCalledExactlyOnceWith("Check whether a buyer paid twice", expect.stringContaining("TLU4AB12CD"));
  await safaricom(id, 0, { receipt: "TLU4ZZ99ZZ" });
  expect(mail.tellOwner).toHaveBeenLastCalledWith("A buyer paid twice", expect.stringContaining("TLU4ZZ99ZZ"));
});

test("a phone gets at most three prompts in ten minutes, across orders", async () => {
  for (let i = 0; i < 3; i++) await sendPrompt(await order(paid, `v${i}`), PHONE);
  await expect(sendPrompt(await order(paid, "v4"), PHONE)).rejects.toThrow("several prompts");
});

test("two orders at the same moment can't both send a phone its third prompt", async () => {
  for (const v of ["a", "b"]) await sendPrompt(await order(paid, v), PHONE);
  const last = [await order(paid, "c"), await order(paid, "d")];
  const results = await Promise.allSettled(last.map((o) => sendPrompt(o, PHONE)));
  expect(results.filter((r) => r.status === "fulfilled")).toHaveLength(1);
  expect(results.find((r) => r.status === "rejected")).toMatchObject({ reason: { status: 429 } });
});

test("a prompt with no clear answer can still be paid, and is given up on once it has closed", async () => {
  const o = await order();
  prompt.mockRejectedValueOnce(new Error("timeout"));
  await sendPrompt(o, PHONE);
  expect(await orderState(o.token, -1)).toMatchObject({ state: "waiting" });
  await expect(sendPrompt(o, PHONE)).rejects.toThrow("already sent");
  await db().update(payments).set(ageBy(80_000));
  expect(await orderState(o.token)).toMatchObject({ state: "failed" });
  const { id: payment } = await paymentOf(o.id);
  await safaricom("ws_late", 0, { payment });
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: "TLU4AB12CD" });
  expect(await paymentOf(o.id)).toMatchObject({ checkoutRequestId: "ws_late" });
});

test("a prompt Safaricom refuses can be tried again at once", async () => {
  const o = await order();
  prompt.mockRejectedValueOnce(new client.PromptRefused("no"));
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
  await db().update(orders).set({ linkExpiresAt: ago(1), linksEmailedAt: ago(11 * 60_000) });
  await expect(takeDownload(o.token)).rejects.toThrow("run out");
  expect(await (await orderStatus(new Request("http://x"), params({ token: o.token }))).json()).toEqual({ state: "paid", downloadsLeft: 0 });
  mail.sendDownloadLinks.mockClear();
  await resendLinks("JANE@example.com ");
  await takeDownload(o.token);
  await resendLinks("jane@example.com");
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
  await resendLinks("nobody@example.com");
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
});

test("a link used up minutes after it was emailed works again, without another email", async () => {
  const o = await order(free);
  for (let i = 0; i < 5; i++) await takeDownload(o.token);
  await resendLinks("jane@example.com");
  await takeDownload(o.token);
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
});

test("an email that failed can be asked for again at once", async () => {
  mail.sendDownloadLinks.mockResolvedValueOnce(false).mockResolvedValueOnce(false);
  await order(free);
  for (let i = 0; i < 3; i++) await resendLinks("jane@example.com");
  expect(mail.sendDownloadLinks).toHaveBeenCalledTimes(3); // failed, failed, sent, then nothing
});

test("a buyer keeps the last version from their first year", () => {
  const product = { ...paid, version: "1.2", updatedOn: "2028-06-01", earlier: [{ version: "1.0", updatedOn: "2026-12-30" }, { version: "1.1", updatedOn: "2027-12-01" }] };
  const boughtOn = (day: string) => versionFor(product, { version: "1.0", createdAt: new Date(day) });
  expect(boughtOn("2027-01-05")).toBe("1.1");
  expect(boughtOn("2027-07-01")).toBe("1.2");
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
  await claimPayment(a.token, "TLU4AB12CD");
  expect(mail.tellOwner).toHaveBeenCalledOnce();
  expect(await findOrder(a.token)).toMatchObject({ status: "pending", claimedCode: "TLU4AB12CD" });
  expect(await confirmByHand(a.number, "TLU4AB12CD")).toMatchObject({ status: "paid" });
  await expect(confirmByHand(b.number, "TLU4AB12CD")).rejects.toThrow("already used");
});

test("one order can't fill the owner's inbox with codes", async () => {
  const o = await order();
  const codes = Array.from({ length: 6 }, (_, n) => claimPayment(o.token, `TLU4AB12C${n}`));
  const results = await Promise.allSettled(codes);
  expect(results.filter((r) => r.status === "fulfilled")).toHaveLength(3);
  expect(mail.tellOwner).toHaveBeenCalledTimes(3);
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

test("orders sent at the same moment can't pass the limit together", async () => {
  for (let i = 0; i < 9; i++) await order(paid, "same");
  const results = await Promise.allSettled([order(free, "same"), order(free, "same")]);
  expect(results.filter((r) => r.status === "fulfilled")).toHaveLength(1);
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
});
