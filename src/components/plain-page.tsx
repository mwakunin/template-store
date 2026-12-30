/** Layout for the short pages of terms. */
export function PlainPage({ title, sections }: { title: string; sections: [heading: string, lines: string[]][] }) {
  return (
    <div className="mx-auto max-w-2xl px-5 pt-12">
      <h1 className="text-3xl font-bold tracking-tight">{title}</h1>
      {sections.map(([heading, lines]) => (
        <section key={heading} className="mt-8">
          <h2 className="text-xl font-bold">{heading}</h2>
          <ul className="mt-2 list-disc space-y-1.5 pl-5">{lines.map((l) => <li key={l}>{l}</li>)}</ul>
        </section>
      ))}
    </div>
  );
}
