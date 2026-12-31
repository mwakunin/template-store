import { z } from "zod";
import { answer } from "@/lib/http";
import { claimPayment } from "@/lib/orders";

const body = z.object({ code: z.string().max(30) });

export const POST = (request: Request, { params }: { params: Promise<{ token: string }> }) => answer(async () => {
  await claimPayment((await params).token, body.parse(await request.json()).code);
  return Response.json({ ok: true });
});
