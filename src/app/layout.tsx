import type { Metadata } from "next";
import Link from "next/link";
import { BRAND } from "@/lib/brand";
import "./globals.css";

export const metadata: Metadata = {
  metadataBase: new URL(process.env.APP_URL || "http://localhost:3020"),
  title: { default: `${BRAND.name}: ${BRAND.tagline}`, template: `%s | ${BRAND.name}` },
  description: "Excel templates for Kenyan businesses: bookkeeping, cashbook, PAYE and invoices. Pay by M-Pesa and download at once.",
};

const footer = [["Licence", "/licence"], ["Refunds", "/refunds"], ["Privacy", "/privacy"], ["Get my downloads", "/downloads"]];

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en-KE">
      <body className="flex min-h-dvh flex-col">
        <header className="border-b border-line">
          <div className="mx-auto flex max-w-6xl items-center justify-between gap-4 px-5 py-4">
            <Link href="/" className="flex items-center gap-2.5 text-lg font-bold">
              <span aria-hidden className="grid size-7 grid-cols-2 grid-rows-2 overflow-hidden rounded-sm border-2 border-brand">
                <span className="bg-brand" /><span className="bg-brand" /><span /><span className="bg-cell" />
              </span>
              {BRAND.name}
            </Link>
            <nav aria-label="Main" className="flex gap-5 text-sm font-semibold sm:text-base">
              <Link href="/#templates" className="hidden hover:underline sm:block">Templates</Link>
              <Link href="/downloads" className="hover:underline">Get my downloads</Link>
            </nav>
          </div>
        </header>
        <main className="flex-1">{children}</main>
        <footer className="mt-20 border-t border-line">
          <div className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-x-8 gap-y-3 px-5 py-8 text-sm text-muted">
            <p>{BRAND.name}. {BRAND.tagline}.</p>
            <nav aria-label="Footer" className="flex flex-wrap gap-x-5 gap-y-2">
              {footer.map(([label, href]) => <Link key={href} href={href} className="hover:underline">{label}</Link>)}
              {BRAND.supportEmail && <a href={`mailto:${BRAND.supportEmail}`} className="hover:underline">{BRAND.supportEmail}</a>}
              {BRAND.whatsapp && <a href={`https://wa.me/${BRAND.whatsapp}`} className="hover:underline">WhatsApp</a>}
            </nav>
          </div>
        </footer>
      </body>
    </html>
  );
}
