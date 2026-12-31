import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { inspect } from "node:util";
import { eq } from "drizzle-orm";
import { migrate } from "drizzle-orm/node-postgres/migrator";
import { afterAll, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { GET as download, HEAD as peek } from "@/app/api/download/[token]/route";
import { POST as callback } from "@/app/api/payments/callback/[secret]/[payment]/route";
import { POST as startOrder } from "@/app/api/orders/route";
import { POST as promptAgain } from "@/app/api/orders/[token]/prompt/route";
import { GET as orderStatus } from "@/app/api/orders/[token]/route";
import { POST as claim } from "@/app/api/orders/[token]/claim/route";
import { POST as resend } from "@/app/api/resend/route";
import OrderPage from "@/app/orders/[token]/page";
import { fileName, getProduct } from "./catalog";
import { closeDb, db } from "./db";
import { orders, ownerAlerts, payments } from "./db/schema";
import { versionFor } from "./files";
import * as client from "./mpesa/client";
import { claimPayment, confirmByHand, createOrder, findOrder, orderState, readOrderNumber, resendLinks, sendPrompt, sweep, takeDownload } from "./orders";

const mail = vi.hoisted(() => ({ sendDownloadLinks: vi.fn(async () => true), tellOwner: vi.fn(async () => true) }));
vi.mock("./email", () => mail);
const later = vi.hoisted(() => vi.fn<(work: () => Promise<void>) => void>());
vi.mock("next/server", () => ({ after: later }));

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
  await db().delete(ownerAlerts);
  vi.clearAllMocks();
  query.mockResolvedValue({ state: "unknown" });
  vi.spyOn(client, "mpesa").mockReturnValue({ prompt, query });
});
afterAll(closeDb);

const order = (product = paid, visitor = "v") => createOrder({ product, email: "Jane@Example.com", phone: null, wantsNews: false, visitor });
const paymentOf = async (orderId: string) => (await db().select().from(payments).where(eq(payments.orderId, orderId)))[0];
const HOUR = 60 * 60_000;
const ago = (ms: number) => new Date(Date.now() - ms);
const ageBy = (ms: number) => ({ createdAt: ago(ms) });
const params = <T extends object>(p: T) => ({ params: Promise.resolve(p) });

async function safaricom(id: string, code: unknown, extra: { amount?: number; receipt?: string; secret?: string; payment?: string } = {}) {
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

test("only a clear 0 from Safaricom means paid", async () => {
  const { o, id } = await prompted();
  for (const code of [null, "", " ", false, [], {}, undefined, "0x0", 0.5]) expect((await safaricom(id, code)).status).toBe(200);
  expect(await findOrder(o.token)).toMatchObject({ status: "pending" });
  expect(await paymentOf(o.id)).toMatchObject({ status: "pending" });
  await safaricom(id, "0");
  expect(await findOrder(o.token)).toMatchObject({ status: "paid" });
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

test("the sweep marks a payment as checked only once it has asked about it", async () => {
  const o = await order();
  await db().insert(payments).values([1, 2].map((n) => ({ orderId: o.id, phone: PHONE, amountCents: 99_900, checkoutRequestId: `late_${n}`, status: "failed" as const, ...ageBy(HOUR - n) })));
  const marked: number[] = [];
  query.mockImplementation(async () => {
    marked.push((await db().select().from(payments)).filter((p) => p.checkedAt).length);
    return { state: "unknown" };
  });
  await sweep();
  expect(marked).toEqual([0, 1]);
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

test("the sale keeps the code of the payment that opened it, whichever callback comes first", async () => {
  const { o, id: first } = await prompted();
  await db().update(payments).set(ageBy(3 * 60_000));
  await sendPrompt(o, PHONE);
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  await sweep(); // the first one opens the order, and no code is known yet
  await db().update(payments).set(ageBy(3 * 60_000));
  await sweep();
  expect(mail.tellOwner).toHaveBeenCalledExactlyOnceWith("A buyer paid twice", expect.anything());
  const second = (await db().select().from(payments)).find((p) => p.checkoutRequestId !== first)!;
  await safaricom(second.checkoutRequestId!, 0, { receipt: "TLU4ZZ99ZZ" });
  expect(await findOrder(o.token)).toMatchObject({ mpesaReceipt: null });
  await safaricom(first, 0);
  expect(await findOrder(o.token)).toMatchObject({ mpesaReceipt: "TLU4AB12CD" });
  expect(mail.tellOwner).toHaveBeenCalledOnce();
});

test("a second payment is found by asking, even when its order is already paid", async () => {
  const { o, id } = await prompted();
  await safaricom(id, 1037);
  await sendPrompt(o, PHONE);
  const second = (await db().select().from(payments).where(eq(payments.status, "pending")))[0];
  await safaricom(second.checkoutRequestId!, 0);
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  await sweep();
  expect(query).toHaveBeenCalledExactlyOnceWith(id);
  expect(mail.tellOwner).toHaveBeenCalledExactlyOnceWith("A buyer paid twice", expect.anything());
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: "TLU4AB12CD" });
});

test("an email to the owner that failed is sent again by the sweep, once", async () => {
  const o = await order();
  mail.tellOwner.mockResolvedValueOnce(false).mockResolvedValueOnce(false);
  await claimPayment(o.token, "TLU4AB12CD");
  await claimPayment(o.token, "TLU4AB12CD");
  await sweep();
  expect(mail.tellOwner).toHaveBeenCalledTimes(1); // too soon: the first try may still be running
  for (let tries = 2; tries <= 3; tries++) {
    await db().update(ownerAlerts).set({ triedAt: ago(5 * 60_000) });
    await Promise.all([sweep(), sweep()]);
    expect(mail.tellOwner).toHaveBeenCalledTimes(tries);
  }
  expect(mail.tellOwner).toHaveBeenLastCalledWith(expect.any(String), expect.stringContaining("TLU4AB12CD"));
  await db().update(ownerAlerts).set({ triedAt: ago(5 * 60_000) });
  await sweep();
  expect(mail.tellOwner).toHaveBeenCalledTimes(3);
});

test("an email to the owner doesn't wait for Safaricom, nor a payment for an email", async () => {
  await prompted();
  await db().update(payments).set(ageBy(3 * 60_000));
  await db().insert(ownerAlerts).values({ subject: "Old news", text: "", triedAt: ago(5 * 60_000) });
  const answer = Promise.withResolvers<client.Outcome>();
  const sent = Promise.withResolvers<boolean>();
  query.mockReturnValueOnce(answer.promise);
  mail.tellOwner.mockReturnValueOnce(sent.promise);
  const swept = sweep();
  try {
    await vi.waitFor(() => { expect(query).toHaveBeenCalledOnce(); expect(mail.tellOwner).toHaveBeenCalledOnce(); });
  } finally {
    answer.resolve({ state: "unknown" });
    sent.resolve(true);
    await swept;
  }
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

test("only the payment the owner didn't confirm is to be refunded, whichever news comes first", async () => {
  const about = (subject: string) => (mail.tellOwner.mock.calls as unknown as [string, string][]).filter((c) => c[0] === subject).map((c) => c[1]);
  for (const [n, extraKnown] of [true, false].entries()) {
    mail.tellOwner.mockClear();
    const [mine, extra] = [`TLU4AB12M${n}`, `TLU4AB12X${n}`];
    const { o, id: a } = await prompted();
    await db().update(payments).set({ phone: "254700000009", ...ageBy(3 * 60_000) });
    await sendPrompt(o, PHONE);
    await db().update(payments).set(ageBy(3 * 60_000));
    const b = (await db().select().from(payments).where(eq(payments.orderId, o.id))).find((p) => p.checkoutRequestId !== a)!.checkoutRequestId!;
    await confirmByHand(o.number, mine); // the code of the second prompt
    if (extraKnown) await safaricom(a, 0, { receipt: extra });
    query.mockResolvedValue({ state: "paid", code: 0, text: "" });
    await sweep();
    await safaricom(b, 0, { receipt: mine });
    await safaricom(a, 0, { receipt: extra });
    expect(about("A buyer paid twice")).toEqual([expect.stringContaining(extra)]);
    expect(about("Check whether a buyer paid twice")).toHaveLength(extraKnown ? 1 : 2);
    expect(await findOrder(o.token)).toMatchObject({ mpesaReceipt: mine });
  }
});

test("asking for another prompt says so when the first one was paid after all", async () => {
  const { o } = await prompted();
  const again = async () => (await promptAgain(new Request("http://x", { method: "POST", body: JSON.stringify({ phone: "0712345678" }) }), params({ token: o.token }))).json();
  await db().update(payments).set(ageBy(80_000));
  expect(await again()).toEqual({ state: "waiting", downloadsLeft: 0 });
  await db().update(payments).set(ageBy(80_000));
  query.mockResolvedValue({ state: "paid", code: 0, text: "" });
  expect(await again()).toEqual({ state: "paid", downloadsLeft: 5 });
  expect(prompt).toHaveBeenCalledTimes(2);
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

test("a payment that lands while the page is asking never looks like a failure", async () => {
  for (let round = 0; round < 8; round++) {
    const { o, id } = await prompted();
    await db().update(payments).set({ phone: `25470000000${round}` });
    let done = false;
    const news = safaricom(id, 0, { receipt: `TLU4AB12C${round}` }).then(() => { done = true; });
    const seen = new Set<string>();
    while (!done) (await Promise.all([1, 2, 3].map(() => orderState(o.token)))).forEach((s) => seen.add(s!.state));
    await news;
    expect([...seen].filter((s) => s !== "waiting" && s !== "paid")).toEqual([]);
  }
});

test("a prompt with no clear answer is not called a failure, and can still be paid after it has closed", async () => {
  const o = await order();
  prompt.mockRejectedValueOnce(new Error("timeout"));
  await sendPrompt(o, PHONE);
  expect(await orderState(o.token, -1)).toMatchObject({ state: "waiting" });
  await expect(sendPrompt(o, PHONE)).rejects.toThrow("already sent");
  await db().update(payments).set(ageBy(80_000));
  expect(await orderState(o.token)).toMatchObject({ state: "unclear" });
  await db().update(payments).set(ageBy(3 * 60_000));
  expect(await sweep()).toEqual({ checked: 0, stillPending: 0 }); // there is nothing to ask about
  expect(await paymentOf(o.id)).toMatchObject({ status: "pending" });
  const { id: payment } = await paymentOf(o.id);
  await safaricom("ws_late", 0, { payment });
  expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: "TLU4AB12CD" });
  expect(await paymentOf(o.id)).toMatchObject({ checkoutRequestId: "ws_late" });
});

test("a buyer isn't left waiting when Safaricom never gives a clear answer", async () => {
  const { o, id } = await prompted();
  expect(await orderState(o.token, -1)).toMatchObject({ state: "waiting" });
  await db().update(payments).set(ageBy(80_000));
  expect(await orderState(o.token)).toMatchObject({ state: "unclear" });
  await sendPrompt(o, PHONE);
  expect(await orderState(o.token)).toMatchObject({ state: "waiting" });
  await safaricom(id, 0); // the first prompt was paid after all
  expect(await orderState(o.token)).toMatchObject({ state: "paid" });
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

test("a used-up link says so even if the file is missing, and a missing file uses nothing up", async () => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  const o = await order(free);
  const file = path.join(process.env.TEMPLATES_DIR!, fileName(free));
  const both = async () => [await download(new Request("http://x"), params({ token: o.token })), await peek(new Request("http://x"), params({ token: o.token }))].map((r) => r.status);
  rmSync(file);
  try {
    expect(await both()).toEqual([500, 500]);
    expect(await findOrder(o.token)).toMatchObject({ downloadsLeft: 5 });
    await db().update(orders).set({ downloadsLeft: 0 });
    expect(await both()).toEqual([410, 410]);
    await db().update(orders).set({ downloadsLeft: 5, linkExpiresAt: ago(1) });
    expect(await both()).toEqual([410, 410]);
  } finally { writeFileSync(file, `file for ${free.slug}`); log.mockRestore(); }
});

test("looking at a download link without opening it uses nothing up", async () => {
  const o = await order(free);
  const res = await peek(new Request("http://x", { method: "HEAD" }), params({ token: o.token }));
  expect([res.status, res.headers.get("content-length"), await res.text()]).toEqual([200, String("file for daily-cashbook".length), ""]);
  expect(await findOrder(o.token)).toMatchObject({ downloadsLeft: 5 });
  await db().update(orders).set({ downloadsLeft: 0 });
  expect((await peek(new Request("http://x"), params({ token: o.token }))).status).toBe(410);
  expect((await peek(new Request("http://x"), params({ token: (await order()).token }))).status).toBe(402);
});

test("asking for links answers before anything is looked up, so its speed gives nothing away", async () => {
  await order(free);
  await db().update(orders).set({ linksEmailedAt: null });
  mail.sendDownloadLinks.mockClear();
  const res = await resend(new Request("http://x", { method: "POST", body: JSON.stringify({ email: "jane@example.com" }) }));
  expect(await res.json()).toEqual({ ok: true });
  expect(mail.sendDownloadLinks).not.toHaveBeenCalled();
  await later.mock.calls[0][0]();
  expect(mail.sendDownloadLinks).toHaveBeenCalledOnce();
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
  // The same day a year later still counts, in Kenyan time and across a leap day.
  expect(boughtOn("2027-06-01T20:59:00Z")).toBe("1.2");
  expect(boughtOn("2027-05-31T21:00:00Z")).toBe("1.2");
  expect(boughtOn("2027-05-31T20:59:00Z")).toBe("1.1");
  const leap = { ...paid, version: "1.1", updatedOn: "2029-03-01", earlier: [{ version: "1.0", updatedOn: "2026-12-30" }] };
  expect(versionFor(leap, { version: "1.0", createdAt: new Date("2028-02-29T09:00:00Z") })).toBe("1.1");
  expect(versionFor(leap, { version: "1.0", createdAt: new Date("2028-02-28T09:00:00Z") })).toBe("1.0");
});

test("a sale that is saved stays a sale when its email fails and the database goes away", async () => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  const goesAway = () => vi.spyOn(db(), "update").mockImplementationOnce(() => ({ set: () => ({ where: () => Promise.reject(new Error("database is down")) }) }) as never);
  mail.sendDownloadLinks.mockResolvedValueOnce(false);
  let broken = goesAway();
  const res = await startOrder(new Request("http://x", { method: "POST", body: JSON.stringify({ slug: free.slug, email: "a@b.co" }) }));
  broken.mockRestore();
  expect(res.status).toBe(201);
  expect(await findOrder((await res.json()).token)).toMatchObject({ status: "paid" });

  const o = await order();
  broken = goesAway(); // after the alert to the owner went out
  await expect(claimPayment(o.token, "TLU4AB12CD")).resolves.toBeUndefined();
  broken.mockRestore();
  expect(log).toHaveBeenCalledTimes(2);
  log.mockRestore();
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
  expect(await findOrder(a.token)).toMatchObject({ status: "pending", claimedCodes: ["TLU4AB12CD"] });
  expect(await confirmByHand(a.number, "TLU4AB12CD")).toMatchObject({ status: "paid" });
  await expect(confirmByHand(b.number, "TLU4AB12CD")).rejects.toThrow("already used");
});

test("a code that came in for another order can't be used, even one waiting for its refund", async () => {
  const { o, id } = await prompted();
  await db().update(payments).set(ageBy(2 * 60_000));
  await sendPrompt(o, PHONE);
  const extra = (await db().select().from(payments)).find((p) => p.checkoutRequestId !== id)!;
  await safaricom(id, 0);
  await safaricom(extra.checkoutRequestId!, 0, { receipt: "TLU4ZZ99ZZ" });
  const b = await order();
  await expect(confirmByHand(b.number, "TLU4ZZ99ZZ")).rejects.toThrow("already used for TS-");
  expect(await findOrder(b.token)).toMatchObject({ status: "pending" });
});

test("a code the owner typed for the wrong order still opens the right one, and the owner hears of it once", async () => {
  for (const asked of [false, true]) {
    const receipt = asked ? "TLU4AB12CE" : "TLU4AB12CD";
    const { o, id } = await prompted();
    const wrong = await order();
    if (asked) { query.mockResolvedValue({ state: "paid", code: 0, text: "" }); await orderState(o.token, -1); }
    await confirmByHand(wrong.number, receipt);
    mail.tellOwner.mockClear();
    for (let i = 0; i < 2; i++) expect((await safaricom(id, 0, { receipt })).status).toBe(200);
    expect(await findOrder(o.token)).toMatchObject({ status: "paid", mpesaReceipt: null });
    expect(mail.tellOwner).toHaveBeenCalledExactlyOnceWith("A code was used for the wrong order", expect.stringContaining(receipt));
  }
});

test("one code confirmed for two orders at the same moment opens one", async () => {
  const both = [await order(), await order()];
  const results = await Promise.allSettled(both.map((o) => confirmByHand(o.number, "TLU4AB12CD")));
  expect(results.map((r) => r.status).sort()).toEqual(["fulfilled", "rejected"]);
  expect(results.find((r) => r.status === "rejected")).toMatchObject({ reason: { status: 409 } });
});

test("an order number with a mistake in it is refused", () => {
  expect(["TS-00012", "ts-12", " 12 "].map(readOrderNumber)).toEqual([12, 12, 12]);
  for (const typed of ["TS-0001O", "TS-", "TS-1-2", "12a", "", "1.2", "-12"]) expect(() => readOrderNumber(typed)).toThrow("not an order number");
});

test("a code the owner mistyped is refused, and the order stays as it was", async () => {
  const { o, id } = await prompted();
  for (const typed of ["TLU4AB12C", "TLU4AB12CDE", "TLU4AB12C-", ""]) await expect(confirmByHand(o.number, typed)).rejects.toThrow("10 letters and numbers");
  expect(await findOrder(o.token)).toMatchObject({ status: "pending", mpesaReceipt: null });
  await confirmByHand(o.number, " tlu4ab12cd ");
  await safaricom(id, 0);
  expect(mail.tellOwner).not.toHaveBeenCalled();
});

test("confirming by hand says when the email to the buyer failed", async () => {
  const [a, b] = [await order(), await order()];
  mail.sendDownloadLinks.mockResolvedValueOnce(false);
  expect(await confirmByHand(a.number, "TLU4AB12CD")).toMatchObject({ status: "paid", linksEmailedAt: null });
  expect(await confirmByHand(b.number, "TLU4AB12CE")).toMatchObject({ status: "paid", linksEmailedAt: expect.any(Date) });
});

test("a code sent before counts once, even with another in between", async () => {
  const o = await order();
  for (const code of ["TLU4AB12CA", "TLU4AB12CB", "TLU4AB12CA", "tlu4ab12cb", "TLU4AB12CC", "TLU4AB12CA"]) await claimPayment(o.token, code);
  expect(mail.tellOwner).toHaveBeenCalledTimes(3);
  expect(await findOrder(o.token)).toMatchObject({ claimedCodes: ["TLU4AB12CA", "TLU4AB12CB", "TLU4AB12CC"] });
  await expect(claimPayment(o.token, "TLU4AB12CD")).rejects.toThrow("several codes");
});

test("one order can't fill the owner's inbox with codes", async () => {
  const o = await order();
  const codes = Array.from({ length: 6 }, (_, n) => claimPayment(o.token, `TLU4AB12C${n}`));
  const results = await Promise.allSettled(codes);
  expect(results.filter((r) => r.status === "fulfilled")).toHaveLength(3);
  expect(mail.tellOwner).toHaveBeenCalledTimes(3);
});

test("a database fault is logged without the buyer's link, email or phone", async () => {
  const { o, id } = await prompted();
  const { id: payment } = await paymentOf(o.id);
  const logged: unknown[][] = [];
  const logs = (["error", "warn"] as const).map((kind) => vi.spyOn(console, kind).mockImplementation((...args) => { logged.push(args); }));
  // Postgres can quote a value as well, in the detail of its error.
  const fails = async () => { throw Object.assign(new Error(`bad value ${o.token}`), { code: "57P03", detail: o.token }); };
  const inTransaction = { query: async (q: { text: string }) => (q.text.startsWith("begin") || q.text === "rollback" ? { rows: [] } : fails()), release: () => {} };
  const pool = db().$client;
  const broken = [vi.spyOn(pool, "query").mockImplementation(fails), vi.spyOn(pool, "connect").mockImplementation(async () => inTransaction as never)];
  const send = (body: object) => new Request("http://x", { method: "POST", body: JSON.stringify(body) });
  const its = params({ token: o.token });
  try {
    const answers = [
      () => download(new Request("http://x"), its), () => orderStatus(new Request("http://x"), its), () => promptAgain(send({ phone: PHONE }), its),
      () => claim(send({ code: "TLU4AB12CD" }), its), () => startOrder(send({ slug: free.slug, email: o.email })), () => safaricom(id, 0, { payment }),
    ];
    for (const [n, ask] of answers.entries()) {
      expect((await ask()).status).toBe(500);
      expect(logged).toHaveLength(n + 1);
    }
    await resend(send({ email: o.email }));
    await later.mock.calls[0][0]();
    expect(logged).toHaveLength(answers.length + 1);
    logged.push([await OrderPage(its).catch((error: unknown) => error)]); // Next.js logs this one
  } finally {
    for (const mock of [...logs, ...broken]) mock.mockRestore();
  }
  for (const line of logged.map((args) => inspect(args, { depth: 9 }))) {
    expect(line).toContain("Failed query (57P03)");
    expect(line).toMatch(/\n\s+at /); // and still says where
    for (const secret of [o.token, o.email, PHONE, "TLU4AB12CD"]) expect(line).not.toContain(secret);
  }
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

test("a fault before the prompt goes out still brings the buyer to their order", async () => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  const transaction = db().transaction.bind(db());
  const broken = vi.spyOn(db(), "transaction").mockImplementationOnce(transaction).mockRejectedValueOnce(new Error("database is down"));
  const res = await startOrder(new Request("http://x", { method: "POST", body: JSON.stringify({ slug: "monthly-books", email: "a@b.co", phone: "0712345678" }) }));
  broken.mockRestore();
  expect(res.status).toBe(201);
  const { token, notice } = await res.json();
  expect(notice).toContain("Try again");
  expect(prompt).not.toHaveBeenCalled();
  expect(log).toHaveBeenCalledOnce();
  log.mockRestore();
  expect(await orderState(token)).toMatchObject({ state: "unpaid" });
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
