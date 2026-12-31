// Orders, payments and downloads. Every rule about who gets a file is here;
// the routes only read the request and phrase the answer.
import { createHmac, randomBytes } from "node:crypto";
import { and, asc, count, desc, eq, gt, inArray, isNotNull, isNull, lt, ne, or, sql } from "drizzle-orm";
import { getProduct, isFree, type Product } from "./catalog";
import { db } from "./db";
import { orders, ownerAlerts, payments, type Order, type OwnerAlert, type Payment } from "./db/schema";
import { sendDownloadLinks, tellOwner } from "./email";
import { env } from "./env";
import { onSale } from "./files";
import { mpesa, PromptRefused, type Outcome } from "./mpesa/client";

export const DOWNLOADS = 5;
export const LINK_DAYS = 7;
/** How long a buyer has to type their PIN before another prompt may be sent. */
const PROMPT_OPEN_MS = 75_000;
const WINDOW_MS = 10 * 60_000;
const PROMPTS_PER_PHONE = 3;
const ORDERS_PER_VISITOR = 10;
const CLAIMS_PER_ORDER = 3;
const HOUR_MS = 3_600_000;

const ago = (ms: number) => new Date(Date.now() - ms);
type Tx = Parameters<Parameters<ReturnType<typeof db>["transaction"]>[0]>[0];
/** Makes requests about the same thing take turns, so two can't both be the last one a limit allows. */
const takeTurns = (tx: Tx, key: string) => tx.execute(sql`select pg_advisory_xact_lock(hashtextextended(${key}, 0))`);

/** A refusal the buyer should read. Anything else that throws is a fault. */
export class StoreError extends Error {
  constructor(message: string, readonly status = 400) { super(message); }
}

/** Nobody may be asked to pay for a file we don't have. */
async function mustHaveFile(product: Product | undefined): Promise<void> {
  if (!product || !(await onSale(product))) throw new StoreError("This template isn't available just now, so we can't take payment for it. Please try again later.", 503);
}

export const orderNumber = (o: Pick<Order, "number">): string => `TS-${String(o.number).padStart(5, "0")}`;
const freshLink = () => ({ downloadsLeft: DOWNLOADS, linkExpiresAt: new Date(Date.now() + LINK_DAYS * 86_400_000) });
const nowPaid = () => ({ status: "paid" as const, paidAt: new Date(), linksEmailedAt: new Date(), ...freshLink() });
/** What the link is still good for: nothing once it has expired. */
export const downloadsOpen = (o: Order): number => (o.linkExpiresAt && o.linkExpiresAt > new Date() ? o.downloadsLeft : 0);

/** Emails links already marked as emailed, and takes the mark off if that fails, so the buyer can ask again at once. */
async function emailLinks(to: string, bought: Order[]): Promise<boolean> {
  if (await sendDownloadLinks(to, bought)) return true;
  await db().update(orders).set({ linksEmailedAt: null }).where(inArray(orders.id, bought.map((o) => o.id)));
  return false;
}

/** Saves something the owner must hear, in the transaction that made it true. Follow it with `deliver`. */
async function alertOwner(tx: Tx, subject: string, text: string): Promise<OwnerAlert> {
  const [alert] = await tx.insert(ownerAlerts).values({ subject, text }).returning();
  return alert;
}

/** Emails an alert. If that fails it stays unsent, and the sweep tries again. */
async function deliver({ id, subject, text }: OwnerAlert): Promise<void> {
  if (await tellOwner(subject, text)) await db().update(ownerAlerts).set({ sentAt: new Date() }).where(eq(ownerAlerts.id, id));
}

/** Lets us count orders from one visitor without storing their address. */
export const visitorHash = (ip: string): string => createHmac("sha256", env().APP_SECRET).update(ip).digest("hex").slice(0, 32);

export interface NewOrder { product: Product; email: string; phone: string | null; wantsNews: boolean; visitor: string }

export async function createOrder({ product, email, phone, wantsNews, visitor }: NewOrder): Promise<Order> {
  await mustHaveFile(product);
  const free = isFree(product);
  const order = await db().transaction(async (tx) => {
    await takeTurns(tx, `visitor:${visitor}`);
    const [{ recent }] = await tx.select({ recent: count() }).from(orders)
      .where(and(eq(orders.visitorHash, visitor), gt(orders.createdAt, ago(WINDOW_MS))));
    if (recent >= ORDERS_PER_VISITOR) throw new StoreError("Too many orders in a short time. Wait ten minutes, then try again.", 429);
    const [row] = await tx.insert(orders).values({
      token: randomBytes(32).toString("base64url"),
      slug: product.slug,
      productName: product.name,
      version: product.version,
      amountCents: product.priceCents,
      email: email.trim().toLowerCase(),
      phone,
      wantsNews,
      visitorHash: visitor,
      ...(free ? nowPaid() : {}),
    }).returning();
    return row;
  });
  if (free) await emailLinks(order.email, [order]);
  return order;
}

export async function findOrder(token: string): Promise<Order | undefined> {
  const [order] = await db().select().from(orders).where(eq(orders.token, token));
  return order;
}

async function latestPayment(orderId: string): Promise<Payment | undefined> {
  const [payment] = await db().select().from(payments).where(eq(payments.orderId, orderId)).orderBy(desc(payments.createdAt)).limit(1);
  return payment;
}

/** Stops waiting for a prompt. Money that still arrives for it counts all the same. */
const giveUp = (payment: Payment, why: string) => db().update(payments)
  .set({ status: "failed", resultText: why, settledAt: new Date() })
  .where(and(eq(payments.id, payment.id), eq(payments.status, "pending")));

/** Sends the M-Pesa prompt for an unpaid order. */
export async function sendPrompt(order: Order, phone: string): Promise<void> {
  await mustHaveFile(getProduct(order.slug));
  // One prompt at a time per order, or a buyer who taps twice could pay twice.
  const payment = await db().transaction(async (tx) => {
    const [locked] = await tx.select().from(orders).where(eq(orders.id, order.id)).for("update");
    if (locked.status === "paid") throw new StoreError("This order is already paid.", 409);
    const [open] = await tx.select({ id: payments.id }).from(payments)
      .where(and(eq(payments.orderId, order.id), eq(payments.status, "pending"), gt(payments.createdAt, ago(PROMPT_OPEN_MS)))).limit(1);
    if (open) throw new StoreError("We already sent a prompt to your phone. Enter your PIN there, or wait a minute and try again.", 409);
    // A prompt rings a real phone, so nobody can use this to pester a stranger.
    await takeTurns(tx, `phone:${phone}`);
    const [{ sent }] = await tx.select({ sent: count() }).from(payments)
      .where(and(eq(payments.phone, phone), gt(payments.createdAt, ago(WINDOW_MS))));
    if (sent >= PROMPTS_PER_PHONE) throw new StoreError("That number has had several prompts already. Wait ten minutes, then try again.", 429);
    await tx.update(orders).set({ phone }).where(eq(orders.id, order.id));
    // Saved before Safaricom is asked, so no prompt can exist that we don't know of.
    const [row] = await tx.insert(payments).values({ orderId: order.id, phone, amountCents: order.amountCents }).returning();
    return row;
  });

  let checkoutRequestId: string;
  try {
    ({ checkoutRequestId } = await mpesa().prompt({
      paymentId: payment.id, phone, amountCents: order.amountCents, reference: orderNumber(order), description: "Template",
    }));
  } catch (error) {
    console.error(`Prompt for ${orderNumber(order)} failed:`, error);
    // No clear answer: the prompt may be on the phone, so keep waiting. The
    // callback's address names the payment, so it can still be settled.
    if (!(error instanceof PromptRefused)) return;
    await giveUp(payment, "The prompt could not be sent");
    throw new StoreError("M-Pesa could not send the prompt just now. Try again in a minute.", 502);
  }
  try {
    await db().update(payments).set({ checkoutRequestId }).where(eq(payments.id, payment.id));
  } catch (error) {
    // The prompt is out, so this is not a failure either. The callback brings the id again.
    console.error(`Could not save ${checkoutRequestId} for payment ${payment.id}:`, error);
  }
}

/**
 * Records what Safaricom said about a prompt and, if it was paid, opens the
 * download. The callback and our own question both come through here, in any
 * order and any number of times.
 */
export async function settle(payment: Payment, outcome: Outcome, amountCents?: number): Promise<void> {
  if (outcome.state === "unknown") return;

  if (outcome.state !== "paid") {
    await db().update(payments)
      .set({ status: outcome.state, resultCode: outcome.code, resultText: outcome.text, settledAt: new Date() })
      .where(and(eq(payments.id, payment.id), eq(payments.status, "pending")));
    return;
  }
  if (amountCents !== undefined && amountCents !== payment.amountCents) {
    // Saved, because asking Safaricom gives no amount and would open the order.
    const alert = await db().transaction(async (tx) => {
      const [wrong] = await tx.update(payments).set({ reportedCents: amountCents })
        .where(and(eq(payments.id, payment.id), sql`${payments.reportedCents} is distinct from ${amountCents}`)).returning();
      return wrong && alertOwner(tx, "A payment has the wrong amount", `Payment ${payment.id} was for ${payment.amountCents / 100} but M-Pesa reported ${amountCents / 100}. ${wrong.status === "paid" ? "The file had already been released." : "The file was not released."}`);
    });
    if (!alert) return;
    console.error(`Payment ${payment.id}: Safaricom reported ${amountCents} cents, expected ${payment.amountCents}`);
    await deliver(alert);
    return;
  }

  const { receipt } = outcome;
  const { opened, alert } = await db().transaction(async (tx): Promise<{ opened?: Order; alert?: OwnerAlert }> => {
    const [now] = await tx.select().from(payments).where(eq(payments.id, payment.id)).for("update");
    if (now.reportedCents !== null && amountCents === undefined) return {};
    const [order] = await tx.select().from(orders).where(eq(orders.id, payment.orderId)).for("update");
    const [{ others }] = await tx.select({ others: count() }).from(payments)
      .where(and(eq(payments.orderId, order.id), ne(payments.id, payment.id), eq(payments.status, "paid")));
    const paidTwice = async () => ({
      alert: await alertOwner(tx, "A buyer paid twice", `Payment ${payment.id} (${receipt ?? "no receipt yet"}) is for ${orderNumber(order)}, which was already paid. Refund it from your till.`),
    });

    if (now.status === "paid") {
      // Our own question can win the race, and only the callback has the receipt.
      if (!receipt || now.mpesaReceipt) return {};
      await tx.update(payments).set({ mpesaReceipt: receipt }).where(eq(payments.id, payment.id));
      if (!order.mpesaReceipt) await tx.update(orders).set({ mpesaReceipt: receipt }).where(eq(orders.id, order.id));
      const second = order.mpesaReceipt && order.mpesaReceipt !== receipt && others === 0;
      return second ? paidTwice() : {};
    }

    // Money that arrives late still counts, so a prompt we had given up on can
    // become paid. Nothing ever goes from paid back to unpaid.
    await tx.update(payments).set({ status: "paid", resultCode: 0, resultText: outcome.text, mpesaReceipt: receipt, settledAt: new Date() }).where(eq(payments.id, payment.id));
    if (order.status === "pending") {
      const [opened] = await tx.update(orders).set({ mpesaReceipt: receipt, ...nowPaid() }).where(eq(orders.id, order.id)).returning();
      return { opened };
    }
    // The owner can confirm this same money by hand before Safaricom tells us.
    if (receipt && receipt === order.mpesaReceipt) return {};
    if (receipt || others > 0) return paidTwice();
    return {
      alert: await alertOwner(
        tx,
        "Check whether a buyer paid twice",
        `The M-Pesa prompt for ${orderNumber(order)} was paid, and you had already confirmed that order by hand with code ${order.mpesaReceipt}. Look at your statement. If it shows two payments, refund the second. If it shows one, there is nothing to do.`,
      ),
    };
  });

  if (opened) await emailLinks(opened.email, [opened]);
  if (alert) await deliver(alert);
}

/** Settles what a callback says. False if it isn't about a prompt of ours. */
export async function settleCallback(paymentId: string, checkoutRequestId: string, outcome: Outcome, amountCents?: number): Promise<boolean> {
  if (!/^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(paymentId)) return false;
  const [payment] = await db().select().from(payments).where(eq(payments.id, paymentId));
  if (!payment || (payment.checkoutRequestId ?? checkoutRequestId) !== checkoutRequestId) return false;
  if (!payment.checkoutRequestId) await db().update(payments).set({ checkoutRequestId }).where(eq(payments.id, paymentId));
  await settle(payment, outcome, amountCents);
  return true;
}

async function ask(payment: Payment): Promise<void> {
  if (!payment.checkoutRequestId) {
    // Safaricom never said whether it sent this one, so there is nothing to ask
    // about. Once it must have closed, let the buyer try again.
    if (payment.createdAt < ago(PROMPT_OPEN_MS)) await giveUp(payment, "M-Pesa never confirmed that it sent the prompt");
    return;
  }
  try {
    await settle(payment, await mpesa().query(payment.checkoutRequestId));
  } catch (error) {
    // Safaricom being down says nothing about the payment. Leave it pending.
    console.warn(`Could not check payment ${payment.id}:`, error instanceof Error ? error.message : error);
  }
}

/** "unclear": the prompt must have closed by now, and Safaricom still can't say what became of it. */
export type OrderState = "waiting" | "unclear" | "paid" | "cancelled" | "failed" | "unpaid";

/** What the order page shows. Asks Safaricom if the callback is taking long. */
export async function orderState(token: string, askAfterMs = 10_000): Promise<{ order: Order; state: OrderState } | undefined> {
  let order = await findOrder(token);
  if (!order) return undefined;
  if (order.status === "paid") return { order, state: "paid" };
  let payment = await latestPayment(order.id);
  if (payment?.status === "pending" && Date.now() - payment.createdAt.getTime() > askAfterMs) {
    await ask(payment);
    [order, payment] = [(await findOrder(token))!, await latestPayment(order.id)];
    if (order.status === "paid") return { order, state: "paid" };
  }
  if (!payment) return { order, state: "unpaid" };
  if (payment.status === "pending") return { order, state: payment.createdAt < ago(PROMPT_OPEN_MS) ? "unclear" : "waiting" };
  return { order, state: payment.status === "cancelled" ? "cancelled" : "failed" };
}

/** Settles prompts whose buyer closed the page before Safaricom answered, and emails the owner what failed to send. */
export async function sweep(olderThanMs = 2 * 60_000): Promise<{ checked: number; stillPending: number }> {
  const waiting = and(eq(payments.status, "pending"), lt(payments.createdAt, ago(olderThanMs)));
  // A payment can succeed after we heard it failed, and that news can get lost
  // too. So for a day, ask about those once an hour, even if another prompt has
  // paid the order since: this one would be a second payment.
  const maybeLate = and(
    inArray(payments.status, ["failed", "cancelled"]), isNotNull(payments.checkoutRequestId),
    gt(payments.createdAt, ago(24 * HOUR_MS)), or(isNull(payments.checkedAt), lt(payments.checkedAt, ago(HOUR_MS))),
  );
  // Longest unasked first, so payments that stay unclear can't keep the others waiting.
  const due = await db().select().from(payments)
    .where(and(isNull(payments.reportedCents), or(waiting, maybeLate)))
    .orderBy(sql`${payments.checkedAt} asc nulls first`, asc(payments.createdAt)).limit(50);
  for (const payment of due) {
    await ask(payment);
    // Marked one at a time, so a sweep that stops half way leaves the rest for the next one.
    await db().update(payments).set({ checkedAt: new Date() }).where(eq(payments.id, payment.id));
  }
  const [{ left }] = await db().select({ left: count() }).from(payments).where(waiting);

  // Marked before sending, so two sweeps at once don't both send it.
  const unsent = await db().update(ownerAlerts).set({ triedAt: new Date() })
    .where(and(isNull(ownerAlerts.sentAt), lt(ownerAlerts.triedAt, ago(olderThanMs)))).returning();
  for (const alert of unsent) await deliver(alert);
  return { checked: due.length, stillPending: left };
}

/** Uses up one download, or says why not. One statement, so two clicks can't share the last one. */
export async function takeDownload(token: string): Promise<Order> {
  const [order] = await db().update(orders)
    .set({ downloadsLeft: sql`${orders.downloadsLeft} - 1` })
    .where(and(eq(orders.token, token), eq(orders.status, "paid"), gt(orders.downloadsLeft, 0), gt(orders.linkExpiresAt, new Date())))
    .returning();
  if (order) return order;
  const found = await findOrder(token);
  if (!found) throw new StoreError("We could not find that order.", 404);
  if (found.status !== "paid") throw new StoreError("This order has not been paid yet.", 402);
  throw new StoreError("This link has run out. Ask for a new one on the Get my downloads page.", 410);
}

/** Renews and emails the links for everything bought with an address. Says nothing about whether there was any. */
export async function resendLinks(email: string): Promise<void> {
  const address = email.trim().toLowerCase();
  const theirs = and(eq(orders.email, address), eq(orders.status, "paid"));
  // Always renewed, so a link used up minutes after it was emailed works again.
  await db().update(orders).set(freshLink()).where(theirs);
  // Emailed at most once every ten minutes, so the form can't fill someone's inbox.
  const due = await db().update(orders).set({ linksEmailedAt: new Date() })
    .where(and(theirs, or(isNull(orders.linksEmailedAt), lt(orders.linksEmailedAt, ago(WINDOW_MS))))).returning();
  if (due.length > 0) await emailLinks(address, due);
}

/** The buyer says they paid the till by hand. The owner has to confirm it. */
export async function claimPayment(token: string, code: string): Promise<void> {
  const clean = code.trim().toUpperCase();
  if (!/^[A-Z0-9]{10}$/.test(clean)) throw new StoreError("An M-Pesa code has 10 letters and numbers, like TLU4AB12CD.");
  const alert = await db().transaction(async (tx) => {
    const [order] = await tx.update(orders).set({ claimedCode: clean, claims: sql`${orders.claims} + 1` })
      .where(and(eq(orders.token, token), eq(orders.status, "pending"), lt(orders.claims, CLAIMS_PER_ORDER), sql`${orders.claimedCode} is distinct from ${clean}`)).returning();
    return order && alertOwner(
      tx,
      `Check a till payment for ${orderNumber(order)}`,
      `${order.email} says they paid KES ${order.amountCents / 100} with code ${clean}. Find it on your till statement, then run: pnpm orders confirm ${orderNumber(order)} ${clean}`,
    );
  });
  if (!alert) {
    const found = await findOrder(token);
    if (found?.status !== "pending") throw new StoreError("We could not find an unpaid order.", 404);
    if (found.claimedCode === clean) return;
    throw new StoreError("You have sent us several codes already. We will check them by hand and email you.", 429);
  }
  await deliver(alert);
}

/** Run by the owner after seeing the money on the till statement. `linksEmailedAt` is empty if the email failed. */
export async function confirmByHand(number: number, code: string): Promise<Order> {
  const receipt = code.trim().toUpperCase();
  const [used] = await db().select({ number: orders.number }).from(orders).where(eq(orders.mpesaReceipt, receipt));
  if (used) throw new StoreError(`${receipt} was already used for ${orderNumber(used)}.`, 409);
  const [order] = await db().update(orders).set({ mpesaReceipt: receipt, ...nowPaid() })
    .where(and(eq(orders.number, number), eq(orders.status, "pending"))).returning();
  if (!order) throw new StoreError("There is no unpaid order with that number.", 404);
  return (await emailLinks(order.email, [order])) ? order : { ...order, linksEmailedAt: null };
}

export const productOf = (order: Order): Product | undefined => getProduct(order.slug);
