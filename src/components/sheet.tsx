import type { SheetPreview } from "@/lib/previews";

const letter = (i: number) => String.fromCharCode(66 + i);

/** Draws the top of a sheet the way a spreadsheet shows it, from the real file's data. */
export function Sheet({ sheet, rows, cols, compact }: { sheet: SheetPreview; rows?: number; cols?: number; /** Leave out blank rows. */ compact?: boolean }) {
  const widths = sheet.widths.slice(0, cols);
  const shown = compact ? sheet.rows.filter((r) => r.cells.slice(0, cols).some((c) => c.v)) : sheet.rows;
  return (
    <table className="border-collapse text-[11px] leading-tight sm:text-xs" style={{ tableLayout: "fixed", minWidth: "100%", width: `${widths.reduce((a, b) => a + b, 0) * 0.56 + 2.2}em` }}>
      <caption className="sr-only">The {sheet.name} sheet, filled in with a made-up business</caption>
      <colgroup>
        <col style={{ width: "2.2em" }} />
        {widths.map((w, i) => <col key={i} style={{ width: `${w * 0.56}em` }} />)}
      </colgroup>
      <thead aria-hidden>
        <tr className="bg-[#eef2f0] text-muted">
          <td className="border border-line" />
          {widths.map((_, i) => <td key={i} className="border border-line py-0.5 text-center">{letter(i)}</td>)}
        </tr>
      </thead>
      <tbody>
        {shown.slice(0, rows).map((row) => {
          let used = 0;
          return (
            <tr key={row.n}>
              <td aria-hidden className="border border-line bg-[#eef2f0] text-center text-muted">{row.n}</td>
              {row.cells.map((cell, i) => {
                if (used >= widths.length) return null;
                const span = Math.min(cell.span ?? 1, widths.length - used);
                used += span;
                const heading = cell.box && cell.center && cell.bold;
                return (
                  <td
                    key={i}
                    colSpan={span}
                    className={`h-[1.9em] px-1.5 ${heading ? "py-1" : "whitespace-nowrap"} ${cell.box ? "overflow-hidden border border-line text-ellipsis" : ""} ${cell.bold ? "font-bold" : ""} ${cell.right ? "text-right tabular-nums" : cell.center ? "text-center" : ""} ${cell.big ? "py-1.5 text-[1.45em]" : ""}`}
                    style={{ background: cell.bg, color: cell.fg }}
                  >
                    {cell.v}
                  </td>
                );
              })}
            </tr>
          );
        })}
      </tbody>
    </table>
  );
}
