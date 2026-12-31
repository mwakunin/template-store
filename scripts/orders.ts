// The owner's tools until there is an admin page.
//   pnpm orders list                       the last 30 orders
//   pnpm orders confirm TS-00012 TLU4AB12CD   after finding the money on the till statement
//   pnpm orders csv > sales.csv            paid sales, for issuing eTIMS invoices
import "./env";
import { and, desc, eq, gt } from "drizzle-orm";
import { closeDb, db } from "../src/lib/db";
import { orders } from "../src/lib/db/schema";
import { confirmByHand, orderNumber, readOrderNumber, StoreError } from "../src/lib/orders";

const [command, ...args] = process.argv.slice(2);
const day = (d: Date | null) => d?.toLocaleString("en-GB", { timeZone: "Africa/Nairobi", dateStyle: "short", timeStyle: "short" }) ?? "";
// A leading = + - or @ would run as a formula when the file is opened in Excel.
const csv = (v: string | number) => `"${String(v).replace(/^([=+\-@])/, "'$1").replaceAll('"', '""')}"`;

try {
  if (command === "list") {
    const rows = await db().select().from(orders).orderBy(desc(orders.number)).limit(30);
    console.table(rows.map((o) => ({ order: orderNumber(o), when: day(o.createdAt), template: o.slug, KES: o.amountCents / 100, status: o.status, code: o.mpesaReceipt ?? (o.claimedCodes.length > 0 ? `${o.claimedCodes.join(", ")} (check)` : ""), email: o.email })));
  } else if (command === "confirm" && args.length === 2) {
    const order = await confirmByHand(readOrderNumber(args[0]), args[1]);
    console.log(`${orderNumber(order)} is paid. ${order.linksEmailedAt
      ? `The link was emailed to ${order.email}.`
      : `The email to ${order.email} failed. Ask the buyer to use the Get my downloads page.`}`);
  } else if (command === "csv") {
    const rows = await db().select().from(orders).where(and(eq(orders.status, "paid"), gt(orders.amountCents, 0))).orderBy(orders.number);
    console.log(["Order", "Paid", "Template", "KES", "M-Pesa code", "Phone", "Email"].map(csv).join(","));
    for (const o of rows) console.log([orderNumber(o), day(o.paidAt), o.productName, o.amountCents / 100, o.mpesaReceipt ?? "", o.phone ?? "", o.email].map(csv).join(","));
  } else {
    console.log("Use: pnpm orders list | confirm <order> <M-Pesa code> | csv");
    process.exitCode = 1;
  }
} catch (error) {
  if (!(error instanceof StoreError)) throw error;
  console.error(error.message);
  process.exitCode = 1;
} finally {
  await closeDb();
}
