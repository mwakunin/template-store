import { readTemplate } from "@/lib/files";
import { answer } from "@/lib/http";
import { downloadsOpen, findOrder, productOf, StoreError, takeDownload } from "@/lib/orders";

type Props = { params: Promise<{ token: string }> };

const serve = (method: "GET" | "HEAD", { params }: Props) => answer(async () => {
  const { token } = await params;
  const order = await findOrder(token);
  const product = order && productOf(order);
  if (!order || !product) throw new StoreError("We could not find that order.", 404);
  if (order.status !== "paid") throw new StoreError("This order has not been paid yet.", 402);
  // Read first, so a missing file never costs the buyer a download.
  const file = await readTemplate(product, order);
  if (method === "GET") await takeDownload(token);
  else if (downloadsOpen(order) === 0) throw new StoreError("This link has run out.", 410);
  return new Response(method === "GET" ? new Uint8Array(file.data) : null, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="${file.name}"`,
      "Content-Length": String(file.data.length),
      "Cache-Control": "private, no-store",
      "X-Robots-Tag": "noindex",
    },
  });
});

export const GET = (_: Request, props: Props) => serve("GET", props);
/** Link checkers ask with HEAD. Without this, Next.js would run GET and use up a download. */
export const HEAD = (_: Request, props: Props) => serve("HEAD", props);
