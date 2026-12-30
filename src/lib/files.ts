import { access, readFile } from "node:fs/promises";
import path from "node:path";
import { fileName, type Product } from "./catalog";
import type { Order } from "./db/schema";

// Never under public/: that would let anyone download a paid file.
const folder = () => process.env.TEMPLATES_DIR || path.join(process.cwd(), "private", "templates");
const UPDATE_DAYS = 365;

/** False until `pnpm templates` has passed the file in real Excel. */
export const onSale = (product: Product): Promise<boolean> =>
  access(path.join(/*turbopackIgnore: true*/ folder(), fileName(product))).then(() => true, () => false);

/** Buyers get the newest version for a year, then keep the one they last had a right to. */
export async function readTemplate(product: Product, order: Pick<Order, "version" | "createdAt">): Promise<{ name: string; data: Buffer }> {
  const updated = Date.now() - order.createdAt.getTime() < UPDATE_DAYS * 86_400_000;
  const name = fileName({ slug: product.slug, version: updated ? product.version : order.version });
  return { name, data: await readFile(path.join(/*turbopackIgnore: true*/ folder(), name)) };
}
