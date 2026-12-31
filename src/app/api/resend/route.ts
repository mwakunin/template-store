import { after } from "next/server";
import { z } from "zod";
import { withoutValues } from "@/lib/db";
import { answer, emailField } from "@/lib/http";
import { resendLinks } from "@/lib/orders";

const body = z.object({ email: emailField });

/** Always the same answer, and as fast for everyone, so nobody can use it to find out who bought what. */
export const POST = (request: Request) => answer(async () => {
  const { email } = body.parse(await request.json());
  // After the answer has gone: an address with orders takes longer, because it is sent an email.
  after(() => resendLinks(email).catch((error) => console.error("Could not send the links asked for:", withoutValues(error))));
  return Response.json({ ok: true });
});
