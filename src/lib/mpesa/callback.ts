import { timingSafeEqual } from "node:crypto";
import { z } from "zod";
import { env } from "../env";
import { outcomeFor, type Outcome } from "./client";

// Safaricom does not sign its callbacks, so the address carries a secret, and
// nothing in the body decides what an order is for or what it costs. It carries
// the payment's id too, so we know it even if Safaricom's first answer got lost.
// Safaricom may refuse an address with a word like "mpesa" in it.
export const callbackUrl = (paymentId: string): string => `${env().APP_URL}/api/payments/callback/${env().MPESA_CALLBACK_SECRET}/${paymentId}`;

export function sameSecret(given: string, expected: string): boolean {
  const a = Buffer.from(given);
  const b = Buffer.from(expected);
  return a.length === b.length && timingSafeEqual(a, b);
}

const body = z.object({
  Body: z.object({
    stkCallback: z.object({
      CheckoutRequestID: z.string(),
      ResultCode: z.unknown(), // outcomeFor checks it
      ResultDesc: z.string().default(""),
      CallbackMetadata: z.object({
        Item: z.array(z.object({ Name: z.string(), Value: z.union([z.string(), z.number()]).optional() })),
      }).optional(),
    }),
  }),
});

export function readCallback(json: unknown): { checkoutRequestId: string; outcome: Outcome; amountCents?: number } | null {
  const parsed = body.safeParse(json);
  if (!parsed.success) return null;
  const cb = parsed.data.Body.stkCallback;
  const item = (name: string) => cb.CallbackMetadata?.Item.find((i) => i.Name === name)?.Value;
  const amount = item("Amount");
  const receipt = item("MpesaReceiptNumber");
  return {
    checkoutRequestId: cb.CheckoutRequestID,
    outcome: outcomeFor(cb.ResultCode, cb.ResultDesc, receipt === undefined ? undefined : String(receipt)),
    amountCents: amount === undefined ? undefined : Math.round(Number(amount) * 100),
  };
}
