import Link from "next/link";
import { Sheet } from "@/components/sheet";
import { CATEGORIES, formatKes, PRODUCTS } from "@/lib/catalog";
import { previewsFor } from "@/lib/previews";

export default function Home() {
  const hero = previewsFor("monthly-books")[0];
  return (
    <>
      <section className="mx-auto grid max-w-6xl items-center gap-10 px-5 pt-12 pb-16 lg:grid-cols-[5fr_7fr] lg:pt-16">
        <div>
          <h1 className="text-4xl font-bold tracking-tight sm:text-5xl">Excel templates made for Kenyan business</h1>
          <p className="mt-5 max-w-prose text-lg text-muted">
            Books, payroll and invoices that already know M-Pesa, VAT, PAYE and eTIMS. Type in the yellow cells and the sheet does the rest.
          </p>
          <div className="mt-7 flex flex-wrap gap-3">
            <Link href="/#templates" className="rounded-md bg-brand px-5 py-3 font-bold text-white hover:bg-brand-dark">See the templates</Link>
            <Link href="/templates/daily-cashbook" className="rounded-md border border-brand px-5 py-3 font-bold text-brand hover:bg-brand-soft">Try a free one</Link>
          </div>
        </div>
        <Link href="/templates/monthly-books" aria-label="Look inside Bookkeeping and monthly profit and loss" className="block max-h-96 overflow-hidden rounded-md border border-line shadow-[0_12px_32px_-18px_rgb(23_35_29/0.45)]">
          <Sheet sheet={hero} rows={18} cols={5} compact />
        </Link>
      </section>

      <div id="templates" className="mx-auto max-w-6xl scroll-mt-6 space-y-14 px-5">
        {CATEGORIES.map((c) => (
          <section key={c.id} aria-labelledby={c.id}>
            <h2 id={c.id} className="border-b-2 border-brand pb-2 text-2xl font-bold">{c.name}</h2>
            <ul className="mt-6 grid gap-6 md:grid-cols-2">
              {PRODUCTS.filter((p) => p.category === c.id).map((p) => (
                <li key={p.slug} className="group relative flex flex-col overflow-hidden rounded-md border border-line hover:border-brand">
                  <div aria-hidden className="h-48 overflow-hidden border-b border-line">
                    <Sheet sheet={previewsFor(p.slug)[0]} rows={9} cols={6} compact />
                  </div>
                  <div className="flex flex-1 items-start justify-between gap-5 p-5">
                    <div>
                      <h3 className="text-lg font-bold">
                        <Link href={`/templates/${p.slug}`} className="group-hover:underline after:absolute after:inset-0">{p.name}</Link>
                      </h3>
                      <p className="mt-1 text-muted">{p.summary}</p>
                    </div>
                    <p className="shrink-0 font-bold tabular-nums">{formatKes(p.priceCents)}</p>
                  </div>
                </li>
              ))}
            </ul>
          </section>
        ))}
      </div>
    </>
  );
}
