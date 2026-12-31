import { sql } from "drizzle-orm";
import { boolean, check, index, integer, pgTable, serial, text, timestamp, uuid } from "drizzle-orm/pg-core";

const at = (name: string) => timestamp(name, { withTimezone: true });

/** One row per checkout or free download. Never deleted. */
export const orders = pgTable("orders", {
  id: uuid("id").primaryKey().defaultRandom(),
  number: serial("number").notNull().unique(),
  /** Random and unguessable: whoever holds it can see the order and download the file. */
  token: text("token").notNull().unique(),
  slug: text("slug").notNull(),
  /** Name, price and version as they were on the day. */
  productName: text("product_name").notNull(),
  version: text("version").notNull(),
  amountCents: integer("amount_cents").notNull(),
  email: text("email").notNull(),
  phone: text("phone"),
  wantsNews: boolean("wants_news").notNull().default(false),
  status: text("status").$type<"pending" | "paid">().notNull().default("pending"),
  /** The M-Pesa code, once Safaricom or the owner has confirmed the money. */
  mpesaReceipt: text("mpesa_receipt").unique(),
  /** A code the buyer typed after paying the till by hand. Not proof of payment. */
  claimedCode: text("claimed_code"),
  /** How many codes they have sent. Each one emails the owner, so it is capped. */
  claims: integer("claims").notNull().default(0),
  paidAt: at("paid_at"),
  downloadsLeft: integer("downloads_left").notNull().default(0),
  linkExpiresAt: at("link_expires_at"),
  /** When the links were last emailed. Empty if that email failed. */
  linksEmailedAt: at("links_emailed_at"),
  visitorHash: text("visitor_hash").notNull(),
  createdAt: at("created_at").notNull().defaultNow(),
}, (t) => [
  index("orders_email_idx").on(t.email),
  index("orders_visitor_idx").on(t.visitorHash, t.createdAt),
  check("orders_status_check", sql`${t.status} in ('pending', 'paid')`),
  check("orders_amount_check", sql`${t.amountCents} >= 0 and ${t.amountCents} % 100 = 0`),
  check("orders_downloads_check", sql`${t.downloadsLeft} >= 0`),
  check("orders_paid_check", sql`(${t.status} = 'paid') = (${t.paidAt} is not null)`),
]);

/** One row per M-Pesa prompt. An order can have several if the first ones fail. */
export const payments = pgTable("payments", {
  id: uuid("id").primaryKey().defaultRandom(),
  orderId: uuid("order_id").notNull().references(() => orders.id),
  phone: text("phone").notNull(),
  amountCents: integer("amount_cents").notNull(),
  /** Set once Safaricom accepts the prompt. Empty if its answer never reached us. */
  checkoutRequestId: text("checkout_request_id").unique(),
  status: text("status").$type<"pending" | "paid" | "cancelled" | "failed">().notNull().default("pending"),
  resultCode: integer("result_code"),
  resultText: text("result_text"),
  mpesaReceipt: text("mpesa_receipt"),
  /** True for the one that paid for the order. Its receipt is the sale's; any other is for a refund. */
  openedOrder: boolean("opened_order").notNull().default(false),
  /** What Safaricom said was paid, when that is not the price. Only the right amount or the owner opens the order after this. */
  reportedCents: integer("reported_cents"),
  /** When the sweep last asked about it. */
  checkedAt: at("checked_at"),
  createdAt: at("created_at").notNull().defaultNow(),
  settledAt: at("settled_at"),
}, (t) => [
  index("payments_order_idx").on(t.orderId),
  index("payments_phone_idx").on(t.phone, t.createdAt),
  index("payments_pending_idx").on(t.createdAt).where(sql`${t.status} = 'pending'`),
  check("payments_status_check", sql`${t.status} in ('pending', 'paid', 'cancelled', 'failed')`),
]);

/** What the owner must act on. Saved together with what happened, and emailed until it goes through. */
export const ownerAlerts = pgTable("owner_alerts", {
  id: uuid("id").primaryKey().defaultRandom(),
  subject: text("subject").notNull(),
  text: text("text").notNull(),
  /** When we last tried to email it. */
  triedAt: at("tried_at").notNull().defaultNow(),
  sentAt: at("sent_at"),
}, (t) => [index("owner_alerts_unsent_idx").on(t.triedAt).where(sql`${t.sentAt} is null`)]);

export type Order = typeof orders.$inferSelect;
export type Payment = typeof payments.$inferSelect;
export type OwnerAlert = typeof ownerAlerts.$inferSelect;
