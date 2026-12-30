// Scripts run outside Next.js, which is what normally reads .env.local.
import { existsSync } from "node:fs";

if (existsSync(".env.local")) process.loadEnvFile(".env.local");
