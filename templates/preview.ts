// Turns the top of a filled-in sheet into plain data the store can draw.
import type ExcelJS from "exceljs";
import { open } from "./engine";
import { FORMAT, type Workbook } from "./kit";

export interface PreviewCell { v?: string; span?: number; bg?: string; fg?: string; bold?: 1; big?: 1; right?: 1; center?: 1; box?: 1 }
export interface SheetPreview { name: string; widths: number[]; rows: { n: number; cells: PreviewCell[] }[] }

const MAX_ROWS = 26;
const MAX_COLS = 11;
const number = (v: number, digits: number, min = digits) => v.toLocaleString("en-KE", { minimumFractionDigits: min, maximumFractionDigits: digits });

function shown(v: string | number | boolean | null, format: string | undefined): string {
  if (v === null || v === "") return "";
  if (typeof v !== "number") return String(v);
  const date = () => new Date(Date.UTC(1899, 11, 30) + v * 86_400_000);
  switch (format) {
    case FORMAT.money: return v === 0 ? "-" : number(v, 2);
    case FORMAT.moneyOrBlank: return v === 0 ? "" : number(v, 2);
    case FORMAT.count: return v === 0 ? "" : number(v, 3, 0);
    case FORMAT.whole: return Math.round(v) === 0 ? "-" : number(v, 0);
    case FORMAT.date: return date().toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric", timeZone: "UTC" });
    case FORMAT.month: return date().toLocaleDateString("en-GB", { month: "short", year: "numeric", timeZone: "UTC" });
    case FORMAT.percent: return `${number(v * 100, 1)}%`;
    case FORMAT.rate: return `${number(v * 100, 2)}%`;
    case '"and above"': return "and above";
    case "#,##0": return number(v, 0);
    case '0.0;[Red]-0.0;"-"': return v === 0 ? "-" : number(v, 1);
    default: return number(v, 2, 0);
  }
}

const hex = (color: Partial<ExcelJS.Color> | undefined) => (color?.argb ? `#${color.argb.slice(2).toLowerCase()}` : undefined);

export function previewSheet(wb: Workbook, names: string[]): SheetPreview[] {
  const book = open(wb);
  return names.map((name) => {
    const ws = wb.getWorksheet(name)!;
    // Column A is only a margin. Hidden columns come last on every sheet.
    let lastCol = Math.min(ws.columnCount, MAX_COLS);
    while (ws.getColumn(lastCol).hidden) lastCol--;
    const rows: SheetPreview["rows"] = [];
    for (let r = 1; r <= Math.min(ws.rowCount, 60) && rows.length < MAX_ROWS; r++) {
      if (ws.getRow(r).hidden) continue;
      const cells: PreviewCell[] = [];
      let hasText = false;
      for (let c = 2; c <= lastCol; c++) {
        const cell = ws.getCell(r, c);
        if (cell.isMerged && cell.master.address !== cell.address) {
          const master = cell.master as unknown as { row: number; col: number };
          if (master.row === r) { const m = cells.at(-1); if (m) m.span = (m.span ?? 1) + 1; } else cells.push({});
          continue;
        }
        const raw = book.value(name, r, c);
        const v = shown(raw, cell.numFmt);
        if (v) hasText = true;
        const fill = cell.fill?.type === "pattern" && cell.fill.pattern === "solid" ? hex(cell.fill.fgColor) : undefined;
        const fg = hex(cell.font?.color);
        const align = cell.alignment?.horizontal;
        cells.push({
          ...(v ? { v } : {}),
          ...(fill && fill !== "#ffffff" ? { bg: fill } : {}),
          ...(fg && fg !== "#17231d" && v ? { fg } : {}),
          ...(cell.font?.bold && v ? { bold: 1 as const } : {}),
          ...((cell.font?.size ?? 11) >= 16 && v ? { big: 1 as const } : {}),
          ...(align === "right" || (!align && typeof raw === "number") ? { right: 1 as const } : {}),
          ...(align === "center" ? { center: 1 as const } : {}),
          ...(cell.border?.left ? { box: 1 as const } : {}),
        });
      }
      // Summaries have spare rows with no category and only dashes.
      const onlyDashes = cells.every((c) => !c.v || c.v === "-");
      if (hasText && onlyDashes) continue;
      rows.push({ n: r, cells });
    }
    return { name, widths: Array.from({ length: lastCol - 1 }, (_, i) => ws.getColumn(i + 2).width ?? 10), rows };
  });
}
