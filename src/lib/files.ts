import { access, readFile } from "node:fs/promises";
import path from "node:path";
import { fileName, type Product } from "./catalog";
import type { Order } from "./db/schema";

// Never under public/: that would let anyone download a paid file.
const folder = () => process.env.TEMPLATES_DIR || path.join(process.cwd(), "private", "templates");
const KENYA_MS = 3 * 3_600_000; // UTC+3 all year

/** False until `pnpm templates` has passed the file in real Excel. */
export const onSale = (product: Product): Promise<boolean> =>
  access(path.join(/*turbopackIgnore: true*/ folder(), fileName(product))).then(() => true, () => false);

type Bought = Pick<Order, "version" | "createdAt">;

/** Buyers get every version released up to the same day a year after they ordered, and keep the last of them for good. */
export function versionFor(product: Product, order: Bought): string {
  const anniversary = new Date(order.createdAt.getTime() + KENYA_MS);
  anniversary.setUTCFullYear(anniversary.getUTCFullYear() + 1); // 29 February becomes 1 March
  const lastDay = anniversary.toISOString().slice(0, 10);
  const theirs = [...(product.earlier ?? []), product].filter((release) => release.updatedOn <= lastDay);
  return theirs.at(-1)?.version ?? order.version;
}

export async function readTemplate(product: Product, order: Bought): Promise<{ name: string; data: Buffer }> {
  const name = fileName({ slug: product.slug, version: versionFor(product, order) });
  return { name, data: await readFile(path.join(/*turbopackIgnore: true*/ folder(), name)) };
}
