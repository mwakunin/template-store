import type { MetadataRoute } from "next";
import { PRODUCTS } from "@/lib/catalog";

export default function sitemap(): MetadataRoute.Sitemap {
  // Not env(): it needs every secret, and this runs during the build.
  const base = (process.env.APP_URL || "http://localhost:3020").replace(/\/$/, "");
  return [
    { url: base },
    ...PRODUCTS.map((p) => ({ url: `${base}/templates/${p.slug}`, lastModified: p.updatedOn })),
    ...["licence", "refunds", "privacy"].map((p) => ({ url: `${base}/${p}` })),
  ];
}
