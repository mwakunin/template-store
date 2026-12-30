import { readTemplate } from "@/lib/files";
import { answer } from "@/lib/http";
import { findOrder, productOf, StoreError, takeDownload } from "@/lib/orders";

export const GET = (_: Request, { params }: { params: Promise<{ token: string }> }) => answer(async () => {
  const { token } = await params;
  const order = await findOrder(token);
  const product = order && productOf(order);
  if (!order || !product) throw new StoreError("We could not find that order.", 404);
  if (order.status !== "paid") throw new StoreError("This order has not been paid yet.", 402);
  // Read first, so a missing file never costs the buyer a download.
  const file = await readTemplate(product, order);
  await takeDownload(token);
  return new Response(new Uint8Array(file.data), {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="${file.name}"`,
      "Content-Length": String(file.data.length),
      "Cache-Control": "private, no-store",
      "X-Robots-Tag": "noindex",
    },
  });
});
