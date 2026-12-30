import { z } from "zod";
import { answer, emailField } from "@/lib/http";
import { resendLinks } from "@/lib/orders";

const body = z.object({ email: emailField });

/** Always the same answer, so nobody can use it to find out who bought what. */
export const POST = (request: Request) => answer(async () => {
  const { email } = body.parse(await request.json());
  await resendLinks(email);
  return Response.json({ ok: true });
});
