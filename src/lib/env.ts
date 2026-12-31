import { z } from "zod";

// Read when first used, not at import, so `next build` works without secrets.
// src/instrumentation.ts checks them as the server starts.
const FOR_REAL_MPESA = ["MPESA_CONSUMER_KEY", "MPESA_CONSUMER_SECRET", "MPESA_PASSKEY", "MPESA_SHORTCODE"] as const;
const schema = z.object({
  DATABASE_URL: z.string().min(1),
  /** Public address of the site, used in emailed links. */
  APP_URL: z.url().transform((u) => u.replace(/\/$/, "")),
  /** Signs nothing public; used to hash visitor addresses for rate limits. */
  APP_SECRET: z.string().min(32),
  MPESA_ENV: z.enum(["fake", "sandbox", "production"]),
  MPESA_CONSUMER_KEY: z.string().optional(),
  MPESA_CONSUMER_SECRET: z.string().optional(),
  MPESA_PASSKEY: z.string().optional(),
  MPESA_SHORTCODE: z.string().optional(),
  MPESA_CALLBACK_SECRET: z.string().min(16),
  CRON_SECRET: z.string().min(16),
  /** The number shown to a buyer whose prompt fails. */
  MPESA_TILL_DISPLAY: z.string().optional(),
  RESEND_API_KEY: z.string().optional(),
  EMAIL_FROM: z.string().optional(),
  OWNER_EMAIL: z.string().optional(),
}).superRefine((e, ctx) => {
  // Without these every prompt is refused, however often the buyer tries again.
  for (const key of e.MPESA_ENV === "fake" ? [] : FOR_REAL_MPESA) {
    if (!e[key]) ctx.addIssue({ code: "custom", path: [key], message: "is required unless MPESA_ENV is fake" });
  }
  if (process.env.NODE_ENV !== "production") return;
  // Safaricom's callbacks and the emailed links both go to this address.
  if (!e.APP_URL.startsWith("https://")) ctx.addIssue({ code: "custom", path: ["APP_URL"], message: "must be the site's public https:// address in production" });
  // The fake M-Pesa hands out paid files for nothing.
  if (e.MPESA_ENV === "fake") ctx.addIssue({ code: "custom", path: ["MPESA_ENV"], message: "must not be fake in production" });
  if (!e.RESEND_API_KEY || !e.EMAIL_FROM) ctx.addIssue({ code: "custom", path: ["RESEND_API_KEY"], message: "RESEND_API_KEY and EMAIL_FROM are required in production" });
  // Till payments wait for the owner, and only this address hears of them.
  if (!e.OWNER_EMAIL) ctx.addIssue({ code: "custom", path: ["OWNER_EMAIL"], message: "is required in production" });
});

let cached: z.infer<typeof schema> | undefined;
export function env() {
  if (cached) return cached;
  // An empty line in .env.local means "not set".
  const parsed = schema.safeParse(Object.fromEntries(Object.entries(process.env).filter(([, v]) => v !== "")));
  if (!parsed.success) {
    throw new Error(`Settings problem: ${parsed.error.issues.map((i) => `${i.path.join(".")} ${i.message}`).join("; ")}`);
  }
  cached = parsed.data;
  return cached;
}

/** Stops a server with a setting missing. Next.js would let it run, and answer every visitor with an error. */
export function checkAtStart(): void {
  try { env(); } catch (error) {
    console.error(error instanceof Error ? error.message : error);
    process.exit(1);
  }
}
