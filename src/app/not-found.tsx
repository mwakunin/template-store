import Link from "next/link";

export default function NotFound() {
  return (
    <div className="mx-auto max-w-xl px-5 pt-16">
      <h1 className="text-3xl font-bold tracking-tight">We can&apos;t find that page</h1>
      <p className="mt-3 text-muted">The link may be old or missing a letter.</p>
      <p className="mt-6 flex gap-6 font-bold text-brand">
        <Link href="/" className="underline">See the templates</Link>
        <Link href="/downloads" className="underline">Get my downloads</Link>
      </p>
    </div>
  );
}
