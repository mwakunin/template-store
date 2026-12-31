import { withoutValues } from "@/lib/db";
import { env } from "@/lib/env";
import { readCallback, sameSecret } from "@/lib/mpesa/callback";
import { settleCallback } from "@/lib/orders";

/** Where Safaricom sends the result of a prompt. The address names the payment: see callbackUrl. */
export async function POST(request: Request, { params }: { params: Promise<{ secret: string; payment: string }> }) {
  const { secret, payment } = await params;
  if (!sameSecret(secret, env().MPESA_CALLBACK_SECRET)) return new Response("Not found", { status: 404 });
  const callback = readCallback(await request.json().catch(() => null));
  try {
    if (!callback) console.warn("M-Pesa callback in a shape we don't know");
    else if (!(await settleCallback(payment, callback.checkoutRequestId, callback.outcome, callback.amountCents))) {
      console.warn("M-Pesa callback for a prompt we did not send");
    }
  } catch (error) {
    // Not saved, so don't say it was. Whether or not Safaricom sends it again,
    // the sweep asks about this payment, even one we already heard had failed.
    console.error("M-Pesa callback failed:", withoutValues(error));
    return Response.json({ ResultCode: 1, ResultDesc: "Try again" }, { status: 500 });
  }
  return Response.json({ ResultCode: 0, ResultDesc: "Accepted" });
}
