import { env } from "@/lib/env";
import { readCallback, sameSecret } from "@/lib/mpesa/callback";
import { settleByRequestId } from "@/lib/orders";

// Safaricom expects this answer. Anything else only makes it send again.
const OK = { ResultCode: 0, ResultDesc: "Accepted" };

export async function POST(request: Request, { params }: { params: Promise<{ secret: string }> }) {
  if (!sameSecret((await params).secret, env().MPESA_CALLBACK_SECRET)) return new Response("Not found", { status: 404 });
  try {
    const callback = readCallback(await request.json());
    if (!callback) console.warn("M-Pesa callback in a shape we don't know");
    else if (!(await settleByRequestId(callback.checkoutRequestId, callback.outcome, callback.amountCents))) {
      console.warn("M-Pesa callback for a prompt we did not send");
    }
  } catch (error) {
    // The payment stays pending, and the sweep asks Safaricom about it.
    console.error("M-Pesa callback failed:", error);
  }
  return Response.json(OK);
}
