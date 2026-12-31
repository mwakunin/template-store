import type { MetadataRoute } from "next";
import { PRODUCTS } from "@/lib/catalog";
import { env } from "@/lib/env";

// Made on request: a build doesn't know the site's address.
export const dynamic = "force-dynamic";

export default function sitemap(): MetadataRoute.Sitemap {
  const base = env().APP_URL;
  return [
    { url: base },
    ...PRODUCTS.map((p) => ({ url: `${base}/templates/${p.slug}`, lastModified: p.updatedOn })),
    ...["licence", "refunds", "privacy"].map((p) => ({ url: `${base}/${p}` })),
  ];
}
