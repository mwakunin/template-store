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

type Bought = Pick<Order, "version" | "createdAt">;

/** Buyers get every version released in the year after they ordered, and keep the last of them for good. */
export function versionFor(product: Product, order: Bought): string {
  const until = order.createdAt.getTime() + UPDATE_DAYS * 86_400_000;
  const theirs = [...(product.earlier ?? []), product].filter((release) => Date.parse(release.updatedOn) <= until);
  return theirs.at(-1)?.version ?? order.version;
}

export async function readTemplate(product: Product, order: Bought): Promise<{ name: string; data: Buffer }> {
  const name = fileName({ slug: product.slug, version: versionFor(product, order) });
  return { name, data: await readFile(path.join(/*turbopackIgnore: true*/ folder(), name)) };
}
