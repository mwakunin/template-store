import type { Metadata } from "next";
import { notFound } from "next/navigation";
import { BuyBox } from "@/components/buy-box";
import { SheetTabs } from "@/components/sheet-tabs";
import { formatKes, getProduct, isFree, PRODUCTS } from "@/lib/catalog";
import { previewsFor } from "@/lib/previews";

type Props = { params: Promise<{ slug: string }> };

export const dynamicParams = false;
export const generateStaticParams = () => PRODUCTS.map(({ slug }) => ({ slug }));

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const product = getProduct((await params).slug);
  return product ? { title: product.name, description: `${product.summary} ${formatKes(product.priceCents)}.` } : {};
}

export default async function TemplatePage({ params }: Props) {
  const product = getProduct((await params).slug);
  if (!product) notFound();
  const updated = new Date(`${product.updatedOn}T00:00:00Z`).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" });
  const facts = [
    ["Works with", "Excel 2016 or newer"],
    ["Version", `${product.version}, updated ${updated}`],
    ["Licence", isFree(product) ? "Free for any business" : "One business, any number of staff"],
    ...(isFree(product) ? [] : [["Updates", "Free for 12 months"]]),
  ];

  return (
    <div className="mx-auto grid max-w-6xl gap-x-12 gap-y-10 px-5 pt-10 lg:grid-cols-[minmax(0,1fr)_21rem]">
      <div>
        <h1 className="text-3xl font-bold tracking-tight sm:text-4xl">{product.name}</h1>
        <p className="mt-4 max-w-prose text-lg text-muted">{product.description}</p>
      </div>
      <div className="lg:row-span-2">
        <div className="lg:sticky lg:top-6">
          <BuyBox slug={product.slug} price={formatKes(product.priceCents)} free={isFree(product)} />
          <dl className="mt-5 space-y-2 text-sm">
            {facts.map(([k, v]) => <div key={k} className="flex gap-3"><dt className="w-24 shrink-0 text-muted">{k}</dt><dd>{v}</dd></div>)}
          </dl>
        </div>
      </div>
      <div className="min-w-0 space-y-10">
        <section aria-labelledby="look">
          <h2 id="look" className="text-xl font-bold">Look inside</h2>
          <p className="mt-1 mb-4 text-muted">This is the real file, filled in with a made-up business. Yours comes empty.</p>
          <SheetTabs sheets={previewsFor(product.slug)} />
        </section>
        {product.limits && (
          <section aria-labelledby="limits">
            <h2 id="limits" className="text-xl font-bold">Before you buy</h2>
            <ul className="mt-3 max-w-prose list-disc space-y-2 pl-5 text-muted">
              {product.limits.map((l) => <li key={l}>{l}</li>)}
            </ul>
          </section>
        )}
        <section aria-labelledby="sheets">
          <h2 id="sheets" className="text-xl font-bold">What each sheet does</h2>
          <dl className="mt-3 divide-y divide-line border-y border-line">
            {product.sheets.map((s) => (
              <div key={s.name} className="grid gap-1 py-3 sm:grid-cols-[11rem_1fr]"><dt className="font-semibold">{s.name}</dt><dd className="text-muted">{s.what}</dd></div>
            ))}
          </dl>
        </section>
      </div>
    </div>
  );
}
