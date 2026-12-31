import { Resend } from "resend";
import { BRAND } from "./brand";
import type { Order } from "./db/schema";
import { env } from "./env";

const escape = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
export const orderUrl = (order: Pick<Order, "token">): string => `${env().APP_URL}/orders/${order.token}`;

async function send(to: string, subject: string, text: string, html: string): Promise<void> {
  const { RESEND_API_KEY, EMAIL_FROM } = env();
  if (!RESEND_API_KEY || !EMAIL_FROM) {
    // Only possible on a developer's computer: env.ts insists on both in production.
    if (process.env.NODE_ENV !== "test") console.log(`\n[email not sent: no RESEND_API_KEY]\nTo: ${to}\nSubject: ${subject}\n${text}\n`);
    return;
  }
  const { error } = await new Resend(RESEND_API_KEY).emails.send({ from: EMAIL_FROM, to, subject, text, html, ...(BRAND.supportEmail ? { replyTo: BRAND.supportEmail } : {}) });
  if (error) throw new Error(error.message);
}

/** False if it failed. That never undoes a payment: the buyer still has the order page. */
export async function sendDownloadLinks(to: string, bought: Order[]): Promise<boolean> {
  const one = bought.length === 1;
  const intro = one ? "Here is your template." : "Here are your templates.";
  const limits = "Each link works for 7 days and 5 downloads. You can ask for a new one at any time on our website.";
  try {
    await send(
      to,
      one ? `Your download: ${bought[0].productName}` : "Your downloads",
      `${intro}\n\n${bought.map((o) => `${o.productName}\n${orderUrl(o)}`).join("\n\n")}\n\n${limits}\n\n${BRAND.name}`,
      `<div style="font-family:Arial,sans-serif;font-size:16px;line-height:1.5;color:#17231d;max-width:560px"><p>${intro}</p>${bought
        .map((o) => `<p><strong>${escape(o.productName)}</strong><br><a href="${escape(orderUrl(o))}" style="color:#0f5a3c">Open the download page</a></p>`)
        .join("")}<p>${limits}</p><p>${escape(BRAND.name)}</p></div>`,
    );
    return true;
  } catch (error) {
    console.error("Download email failed:", error instanceof Error ? error.message : error);
    return false;
  }
}

/** False if it failed. The sweep then tries again. */
export async function tellOwner(subject: string, text: string): Promise<boolean> {
  const to = env().OWNER_EMAIL;
  // Only possible on a developer's computer: env.ts insists on it in production.
  if (!to) { console.warn(`[for the owner] ${subject}: ${text}`); return true; }
  try {
    await send(to, subject, text, `<p>${escape(text)}</p>`);
    return true;
  } catch (error) {
    console.error(`Could not email the owner about "${subject}":`, error instanceof Error ? error.message : error);
    return false;
  }
}
