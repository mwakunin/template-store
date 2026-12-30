import { answer } from "@/lib/http";
import { downloadsOpen, orderState, StoreError } from "@/lib/orders";

export const GET = (_: Request, { params }: { params: Promise<{ token: string }> }) => answer(async () => {
  const found = await orderState((await params).token);
  if (!found) throw new StoreError("We could not find that order.", 404);
  return Response.json({ state: found.state, downloadsLeft: downloadsOpen(found.order) }, { headers: { "Cache-Control": "no-store" } });
});
