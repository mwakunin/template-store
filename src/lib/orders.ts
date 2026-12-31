// Orders, payments and downloads. Every rule about who gets a file is here;
// the routes only read the request and phrase the answer.
import { createHmac, randomBytes } from "node:crypto";
import { and, asc, count, desc, eq, gt, inArray, isNotNull, isNull, lt, ne, or, sql } from "drizzle-orm";
import { getProduct, isFree, type Product } from "./catalog";
import { db, withoutValues } from "./db";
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
/** Reads TS-00012, or just 12. A letter O typed for a zero is refused: dropping it would give someone else's order. */
export function readOrderNumber(typed: string): number {
  const [, digits] = /^(?:TS-)?(\d{1,9})$/i.exec(typed.trim()) ?? [];
  if (!digits) throw new StoreError(`"${typed}" is not an order number. Type it like TS-00012.`);
  return Number(digits);
}
const freshLink = () => ({ downloadsLeft: DOWNLOADS, linkExpiresAt: new Date(Date.now() + LINK_DAYS * 86_400_000) });
const nowPaid = () => ({ status: "paid" as const, paidAt: new Date(), linksEmailedAt: new Date(), ...freshLink() });
/** What the link is still good for: nothing once it has expired. */
export const downloadsOpen = (o: Order): number => (o.linkExpiresAt && o.linkExpiresAt > new Date() ? o.downloadsLeft : 0);

export const linkRanOut = () => new StoreError("This link has run out. Ask for a new one on the Get my downloads page.", 410);

/**
 * Emails links already marked as emailed, and takes the mark off if that fails,
 * so the buyer can ask again at once. It never throws: the sale is already
 * saved, and a fault here must not look like a failed one. Nor does `deliver`.
 */
async function emailLinks(to: string, bought: Order[]): Promise<boolean> {
  if (await sendDownloadLinks(to, bought)) return true;
  await db().update(orders).set({ linksEmailedAt: null }).where(inArray(orders.id, bought.map((o) => o.id)))
    .catch((error) => console.error("Could not save that a download email failed:", withoutValues(error)));
  return false;
}

/** Saves something the owner must hear, in the transaction that made it true. Follow it with `deliver`. */
async function alertOwner(tx: Tx, subject: string, text: string): Promise<OwnerAlert> {
  const [alert] = await tx.insert(ownerAlerts).values({ subject, text }).returning();
  return alert;
}

/** Emails an alert. If that fails it stays unsent, and the sweep tries again. */
async function deliver({ id, subject, text }: OwnerAlert): Promise<void> {
  if (!(await tellOwner(subject, text))) return;
  await db().update(ownerAlerts).set({ sentAt: new Date() }).where(eq(ownerAlerts.id, id))
    .catch((error) => console.error("Could not save that an alert was sent:", withoutValues(error)));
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

/** An order and its latest prompt, read together: a payment that lands between two reads would look like a failure. */
async function orderNow(token: string): Promise<{ order: Order; payment: Payment | null } | undefined> {
  const [found] = await db().select({ order: orders, payment: payments }).from(orders)
    .leftJoin(payments, eq(payments.orderId, orders.id)).where(eq(orders.token, token)).orderBy(desc(payments.createdAt)).limit(1);
  return found;
}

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
    await db().update(payments).set({ status: "failed", resultText: "The prompt could not be sent", settledAt: new Date() })
      .where(and(eq(payments.id, payment.id), eq(payments.status, "pending")));
    throw new StoreError("M-Pesa could not send the prompt just now. Try again in a minute.", 502);
  }
  try {
    await db().update(payments).set({ checkoutRequestId }).where(eq(payments.id, payment.id));
  } catch (error) {
    // The prompt is out, so this is not a failure either. The callback brings the id again.
    console.error(`Could not save ${checkoutRequestId} for payment ${payment.id}:`, withoutValues(error));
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
    // The owner may be confirming an order with this same code just now.
    if (receipt) await takeTurns(tx, `receipt:${receipt}`);
    const [now] = await tx.select().from(payments).where(eq(payments.id, payment.id)).for("update");
    if (now.reportedCents !== null && amountCents === undefined) return {};
    if (now.status === "paid" && (!receipt || now.mpesaReceipt)) return {};
    const [order] = await tx.select().from(orders).where(eq(orders.id, payment.orderId)).for("update");
    // None if the owner confirmed the order by hand. Then only a code can tell whether this is the same money.
    const [opener] = await tx.select({ id: payments.id }).from(payments).where(and(eq(payments.orderId, order.id), eq(payments.openedOrder, true)));
    const paidTwice = async () => ({
      alert: await alertOwner(tx, "A buyer paid twice", `Payment ${payment.id} (${receipt ?? "no receipt yet"}) is for ${orderNumber(order)}, which was already paid. Refund it from your till.`),
    });
    // One code belongs to one order. If the owner typed this one for another order, that one may not be paid.
    const [other] = receipt ? await tx.select({ number: orders.number }).from(orders).where(and(eq(orders.mpesaReceipt, receipt), ne(orders.id, order.id))) : [];
    const usedElsewhere = async () => ({
      alert: await alertOwner(tx, "A code was used for the wrong order", `${receipt} came in for ${orderNumber(order)}, but you confirmed ${orderNumber(other)} with it. Check on your statement that ${orderNumber(other)} was paid for too.`),
    });

    if (now.status === "paid") {
      // Our own question won the race, and only the callback has the receipt.
      await tx.update(payments).set({ mpesaReceipt: receipt }).where(eq(payments.id, payment.id));
      if (other) return usedElsewhere();
      if (now.openedOrder) await tx.update(orders).set({ mpesaReceipt: receipt }).where(eq(orders.id, order.id));
      return opener || order.mpesaReceipt === receipt ? {} : paidTwice();
    }

    // Money that arrives late still counts, so a prompt we had given up on can
    // become paid. Nothing ever goes from paid back to unpaid.
    const openedOrder = order.status === "pending";
    await tx.update(payments).set({ status: "paid", resultCode: 0, resultText: outcome.text, mpesaReceipt: receipt, openedOrder, settledAt: new Date() }).where(eq(payments.id, payment.id));
    if (openedOrder) {
      const [opened] = await tx.update(orders).set({ mpesaReceipt: other ? null : receipt, ...nowPaid() }).where(eq(orders.id, order.id)).returning();
      return { opened, ...(other && await usedElsewhere()) };
    }
    if (other) return usedElsewhere();
    // The owner can confirm this same money by hand before Safaricom tells us.
    if (receipt && receipt === order.mpesaReceipt) return {};
    if (receipt || opener) return paidTwice();
    return {
      alert: await alertOwner(
        tx,
        "Check whether a buyer paid twice",
        `The M-Pesa prompt for ${orderNumber(order)} was paid, and you had already confirmed that order by hand with code ${order.mpesaReceipt}. Look at your statement. If this buyer made a payment besides ${order.mpesaReceipt}, refund it. If not, there is nothing to do.`,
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
  // Safaricom never said whether it sent this one, so there is nothing to ask
  // about. That is no failure: its callback can still settle it.
  if (!payment.checkoutRequestId) return;
  try {
    await settle(payment, await mpesa().query(payment.checkoutRequestId));
  } catch (fault) {
    // Safaricom being down says nothing about the payment. Leave it pending.
    const error = withoutValues(fault);
    console.warn(`Could not check payment ${payment.id}:`, error instanceof Error ? error.message : error);
  }
}

/** "unclear": the prompt must have closed by now, and Safaricom still can't say what became of it. */
export type OrderState = "waiting" | "unclear" | "paid" | "cancelled" | "failed" | "unpaid";

/** What the order page shows. Asks Safaricom if the callback is taking long. */
export async function orderState(token: string, askAfterMs = 10_000): Promise<{ order: Order; state: OrderState } | undefined> {
  let found = await orderNow(token);
  if (found?.order.status === "pending" && found.payment?.status === "pending" && Date.now() - found.payment.createdAt.getTime() > askAfterMs) {
    await ask(found.payment);
    found = await orderNow(token);
  }
  if (!found) return undefined;
  const { order, payment } = found;
  if (order.status === "paid") return { order, state: "paid" };
  if (!payment) return { order, state: "unpaid" };
  if (payment.status === "pending") return { order, state: payment.createdAt < ago(PROMPT_OPEN_MS) ? "unclear" : "waiting" };
  return { order, state: payment.status === "cancelled" ? "cancelled" : "failed" };
}

/** Settles prompts whose buyer closed the page before Safaricom answered, and emails the owner what failed to send. */
export async function sweep(olderThanMs = 2 * 60_000): Promise<{ checked: number; stillPending: number }> {
  // Together, so a slow Safaricom can't hold up an email, or a slow email a payment.
  const [checked] = await Promise.all([askAgain(olderThanMs), tellAgain(olderThanMs)]);
  return checked;
}

async function askAgain(olderThanMs: number): Promise<{ checked: number; stillPending: number }> {
  const canAsk = isNotNull(payments.checkoutRequestId);
  const waiting = and(canAsk, eq(payments.status, "pending"), lt(payments.createdAt, ago(olderThanMs)));
  // A payment can succeed after we heard it failed, and that news can get lost
  // too. So for a day, ask about those once an hour, even if another prompt has
  // paid the order since: this one would be a second payment.
  const maybeLate = and(
    canAsk, inArray(payments.status, ["failed", "cancelled"]),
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
  return { checked: due.length, stillPending: left };
}

async function tellAgain(olderThanMs: number): Promise<void> {
  // Marked before sending, so two sweeps at once don't both send it.
  const unsent = await db().update(ownerAlerts).set({ triedAt: new Date() })
    .where(and(isNull(ownerAlerts.sentAt), lt(ownerAlerts.triedAt, ago(olderThanMs)))).returning();
  for (const alert of unsent) await deliver(alert);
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
  throw linkRanOut();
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

/** An M-Pesa code as it was typed, by the buyer or the owner. */
function readCode(typed: string): string {
  const code = typed.trim().toUpperCase();
  if (!/^[A-Z0-9]{10}$/.test(code)) throw new StoreError("An M-Pesa code has 10 letters and numbers, like TLU4AB12CD.");
  return code;
}

/** The buyer says they paid the till by hand. The owner has to confirm it. */
export async function claimPayment(token: string, code: string): Promise<void> {
  const clean = readCode(code);
  const alert = await db().transaction(async (tx) => {
    const [order] = await tx.update(orders).set({ claimedCodes: sql`array_append(${orders.claimedCodes}, ${clean})` })
      .where(and(eq(orders.token, token), eq(orders.status, "pending"), sql`cardinality(${orders.claimedCodes}) < ${CLAIMS_PER_ORDER}`, sql`${clean} <> all(${orders.claimedCodes})`)).returning();
    return order && alertOwner(
      tx,
      `Check a till payment for ${orderNumber(order)}`,
      `${order.email} says they paid KES ${order.amountCents / 100} with code ${clean}. Find it on your till statement, then run: pnpm orders confirm ${orderNumber(order)} ${clean}`,
    );
  });
  if (!alert) {
    const found = await findOrder(token);
    if (found?.status !== "pending") throw new StoreError("We could not find an unpaid order.", 404);
    if (found.claimedCodes.includes(clean)) return;
    throw new StoreError("You have sent us several codes already. We will check them by hand and email you.", 429);
  }
  await deliver(alert);
}

/** Run by the owner after seeing the money on the till statement. `linksEmailedAt` is empty if the email failed. */
export async function confirmByHand(number: number, code: string): Promise<Order> {
  const receipt = readCode(code);
  const order = await db().transaction(async (tx) => {
    await takeTurns(tx, `receipt:${receipt}`);
    // Payments too: the code of a second payment for an order, waiting for its refund, is only there.
    const [used] = await tx.select({ number: orders.number }).from(orders).leftJoin(payments, eq(payments.orderId, orders.id))
      .where(or(eq(orders.mpesaReceipt, receipt), and(eq(payments.mpesaReceipt, receipt), ne(orders.number, number)))).limit(1);
    if (used) throw new StoreError(`${receipt} was already used for ${orderNumber(used)}.`, 409);
    const [row] = await tx.update(orders).set({ mpesaReceipt: receipt, ...nowPaid() })
      .where(and(eq(orders.number, number), eq(orders.status, "pending"))).returning();
    if (!row) throw new StoreError("There is no unpaid order with that number.", 404);
    return row;
  });
  return (await emailLinks(order.email, [order])) ? order : { ...order, linksEmailedAt: null };
}

export const productOf = (order: Order): Product | undefined => getProduct(order.slug);
