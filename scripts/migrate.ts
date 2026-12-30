import "./env";
import { migrate } from "drizzle-orm/node-postgres/migrator";
import { closeDb, db } from "../src/lib/db";

await migrate(db(), { migrationsFolder: "drizzle" });
await closeDb();
console.log("Database is up to date");
