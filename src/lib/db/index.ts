import { DrizzleQueryError } from "drizzle-orm/errors";
import { drizzle, type NodePgDatabase } from "drizzle-orm/node-postgres";
import { Pool } from "pg";
import { env } from "../env";
import * as schema from "./schema";

type Db = NodePgDatabase<typeof schema> & { $client: Pool };
// Kept on globalThis so hot reload in development doesn't open a new pool each time.
const held = globalThis as unknown as { storePool?: Pool; storeDb?: Db };

export function db(): Db {
  if (!held.storePool) {
    held.storePool = new Pool({ connectionString: env().DATABASE_URL, max: 10 });
    // The pool drops an idle connection that breaks. With nobody listening, Node would stop the whole program.
    held.storePool.on("error", (error) => console.error("An idle database connection broke:", error.message));
  }
  held.storeDb ??= drizzle(held.storePool, { schema });
  return held.storeDb;
}

/**
 * A fault that is safe to log. Drizzle puts a failed query's values in its error,
 * and Postgres can quote them too: an order's token, a buyer's email or phone.
 */
export function withoutValues(error: unknown): unknown {
  if (!(error instanceof DrizzleQueryError)) return error;
  const cause = error.cause as (Error & { code?: string }) | undefined;
  // Anything Postgres itself refuses has a code. Only the driver's own fixed messages come without one.
  const safe = new Error(`Failed query (${cause?.code ?? cause?.message ?? "no reason given"}): ${error.query}`);
  safe.stack = [`Error: ${safe.message}`, ...(error.stack ?? "").split("\n").filter((line) => /^\s+at /.test(line))].join("\n");
  return safe;
}

export async function closeDb(): Promise<void> {
  await held.storePool?.end();
  held.storePool = undefined;
  held.storeDb = undefined;
}
