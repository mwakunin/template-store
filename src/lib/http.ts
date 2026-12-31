import { z } from "zod";
import { withoutValues } from "./db";
import { StoreError, visitorHash } from "./orders";
import { normalizePhone } from "./mpesa/phone";

export const emailField = z.string().trim().max(200).pipe(z.email("Type a full email address, like jane@example.com."));
export const phoneField = z.string().max(30).transform((typed, ctx) => {
  const phone = normalizePhone(typed);
  if (!phone) { ctx.addIssue({ code: "custom", message: "Type a Safaricom number, like 0712 345 678." }); return z.NEVER; }
  return phone;
});

/** Runs a handler, turning refusals into a message and faults into a plain apology. */
export async function answer(work: () => Promise<Response>): Promise<Response> {
  try {
    return await work();
  } catch (error) {
    if (error instanceof StoreError) return Response.json({ error: error.message }, { status: error.status });
    if (error instanceof z.ZodError) return Response.json({ error: error.issues[0].message }, { status: 400 });
    if (error instanceof SyntaxError) return Response.json({ error: "The request could not be read." }, { status: 400 });
    console.error(withoutValues(error));
    return Response.json({ error: "Something went wrong on our side. Please try again." }, { status: 500 });
  }
}

/**
 * The visitor's address, for rate limits. Each proxy in front of the app adds
 * one entry on the right, and anything further left can be made up by the
 * visitor, so count from the right. TRUSTED_PROXIES is how many you run.
 */
export function visitor(request: Request): string {
  const hops = (request.headers.get("x-forwarded-for") ?? "").split(",").map((s) => s.trim()).filter(Boolean);
  return visitorHash(hops.at(-(Number(process.env.TRUSTED_PROXIES) || 1)) ?? hops[0] ?? "local");
}
