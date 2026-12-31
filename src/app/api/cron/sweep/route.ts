import { env } from "@/lib/env";
import { sameSecret } from "@/lib/mpesa/callback";
import { sweep } from "@/lib/orders";

/** Run every few minutes by a scheduler, with "Authorization: Bearer <CRON_SECRET>". */
export async function POST(request: Request) {
  const given = request.headers.get("authorization")?.replace(/^Bearer /, "") ?? "";
  if (!sameSecret(given, env().CRON_SECRET)) return new Response("Not found", { status: 404 });
  return Response.json(await sweep());
}
