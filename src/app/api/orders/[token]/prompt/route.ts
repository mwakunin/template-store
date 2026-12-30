import { z } from "zod";
import { answer, phoneField } from "@/lib/http";
import { orderState, sendPrompt, StoreError } from "@/lib/orders";

const body = z.object({ phone: phoneField });

/** Sends another prompt, after asking Safaricom what became of the last one. */
export const POST = (request: Request, { params }: { params: Promise<{ token: string }> }) => answer(async () => {
  const { phone } = body.parse(await request.json());
  const found = await orderState((await params).token, 0);
  if (!found) throw new StoreError("We could not find that order.", 404);
  if (found.state !== "paid") await sendPrompt(found.order, phone);
  return Response.json({ ok: true });
});
