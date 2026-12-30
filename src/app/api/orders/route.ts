import { z } from "zod";
import { getProduct, isFree } from "@/lib/catalog";
import { answer, emailField, phoneField, visitor } from "@/lib/http";
import { createOrder, sendPrompt, StoreError } from "@/lib/orders";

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
    // The order exists either way, so send the buyer to its page to try again.
    try { await sendPrompt(order, phone); } catch (error) {
      if (!(error instanceof StoreError)) throw error;
      notice = error.message;
    }
  }
  return Response.json({ token: order.token, notice }, { status: 201 });
});
