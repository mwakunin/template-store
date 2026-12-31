import { z } from "zod";
import { getProduct, isFree } from "@/lib/catalog";
import { withoutValues } from "@/lib/db";
import { answer, emailField, phoneField, visitor } from "@/lib/http";
import { createOrder, orderNumber, sendPrompt, StoreError } from "@/lib/orders";

const body = z.object({ slug: z.string().max(80), email: emailField, phone: z.string().max(30).optional(), wantsNews: z.boolean().default(false) });

/** Starts an order. A free template is ready at once; a paid one sends the M-Pesa prompt. */
export const POST = (request: Request) => answer(async () => {
  const input = body.parse(await request.json());
  const product = getProduct(input.slug);
  if (!product) throw new StoreError("We could not find that template.", 404);
  const phone = isFree(product) ? null : phoneField.parse(input.phone ?? "");

  const order = await createOrder({ product, email: input.email, phone, wantsNews: input.wantsNews, visitor: visitor(request) });
  let notice: string | undefined;
  if (phone) {
    // The order is saved and no prompt went out, so send the buyer to its page to try again.
    try { await sendPrompt(order, phone); } catch (error) {
      if (!(error instanceof StoreError)) console.error(`Prompt for ${orderNumber(order)} failed:`, withoutValues(error));
      notice = error instanceof StoreError ? error.message : "We could not send the M-Pesa prompt just now. Try again in a minute.";
    }
  }
  return Response.json({ token: order.token, notice }, { status: 201 });
});
