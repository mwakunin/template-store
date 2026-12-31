import { drizzle, type NodePgDatabase } from "drizzle-orm/node-postgres";
import { Pool } from "pg";
import { env } from "../env";
import * as schema from "./schema";

type Db = NodePgDatabase<typeof schema>;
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

export async function closeDb(): Promise<void> {
  await held.storePool?.end();
  held.storePool = undefined;
  held.storeDb = undefined;
}
