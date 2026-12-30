import { drizzle, type NodePgDatabase } from "drizzle-orm/node-postgres";
import { Pool } from "pg";
import { env } from "../env";
import * as schema from "./schema";

type Db = NodePgDatabase<typeof schema>;
// Kept on globalThis so hot reload in development doesn't open a new pool each time.
const held = globalThis as unknown as { storePool?: Pool; storeDb?: Db };

export function db(): Db {
  held.storePool ??= new Pool({ connectionString: env().DATABASE_URL, max: 10 });
  held.storeDb ??= drizzle(held.storePool, { schema });
  return held.storeDb;
}

export async function closeDb(): Promise<void> {
  await held.storePool?.end();
  held.storePool = undefined;
  held.storeDb = undefined;
}
