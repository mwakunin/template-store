// Calculates a template without Excel, so its checks also run on any computer
// and in CI. HyperFormula is a test tool only, never shipped to buyers. It is
// pinned to 3.4.0, which is GPL-3.0: version 4 is proprietary and needs a paid key.
// finish.ps1 repeats the same checks in real Excel before a file is published. Real
// Excel is stricter: this engine reads a whole list where Excel 2016 may read one cell.
import type ExcelJS from "exceljs";
import { DetailedCellError, FunctionArgumentType, FunctionPlugin, HyperFormula, type RawCellContent } from "hyperformula";
import type { ExcelCheck, Workbook } from "./kit";

const EPOCH = Date.UTC(1899, 11, 30);
const serial = (d: Date) => (d.getTime() - EPOCH) / 86_400_000;

// HyperFormula's own TEXT ignores thousands separators and month names. This one
// knows the formats our sentences use, and refuses any other instead of guessing.
const english = (v: number, o: Intl.DateTimeFormatOptions) => new Date(EPOCH + v * 86_400_000).toLocaleDateString("en-GB", { ...o, timeZone: "UTC" });
const amount = (v: number, digits: number) => v.toLocaleString("en-US", { minimumFractionDigits: digits, maximumFractionDigits: digits });
const TEXT_FORMATS: Record<string, (v: number) => string> = {
  "#,##0": (v) => amount(v, 0),
  "#,##0.00": (v) => amount(v, 2),
  mmm: (v) => english(v, { month: "short" }),
  "0.0%": (v) => `${(v * 100).toFixed(1)}%`,
  "d mmm yyyy": (v) => english(v, { day: "numeric", month: "short", year: "numeric" }),
  "mmmm yyyy": (v) => english(v, { month: "long", year: "numeric" }),
};
class TextPlugin extends FunctionPlugin {
  static implementedFunctions = {
    TEXT: { method: "text", parameters: [{ argumentType: FunctionArgumentType.NUMBER }, { argumentType: FunctionArgumentType.STRING }] },
  };
  text(ast: { args: never }, state: never): unknown {
    return this.runFunction(ast.args, state, this.metadata("TEXT"), (value: number, format: string) => {
      const write = TEXT_FORMATS[format];
      if (!write) throw new Error(`Add the format ${format} to TEXT_FORMATS in engine.ts`);
      return write(value);
    });
  }
}
HyperFormula.registerFunctionPlugin(TextPlugin, { enGB: { TEXT: "TEXT" } });

// INDEX(list,0) is how Excel 2016 is told to read a whole list. This engine always
// does, and doesn't know that form.
const readable = (formula: string) => formula.replace(/MATCH\(1,INDEX\((.+?),0\),0\)/g, "MATCH(1,$1,0)");

function raw(cell: ExcelJS.Cell): RawCellContent {
  if (cell.isMerged && cell.master.address !== cell.address) return null;
  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return serial(v);
  if (typeof v === "object" && "formula" in v) return `=${readable(v.formula ?? "")}`;
  if (typeof v === "string") return `'${v}`;
  if (typeof v === "number") return v;
  throw new Error(`Unexpected value in ${cell.address}`);
}

export function open(wb: Workbook) {
  const sheets: Record<string, RawCellContent[][]> = {};
  for (const ws of wb.worksheets) {
    sheets[ws.name] = Array.from({ length: ws.rowCount }, (_, r) =>
      Array.from({ length: ws.columnCount }, (_, c) => raw(ws.getCell(r + 1, c + 1))));
  }
  const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: "gpl-v3", useArrayArithmetic: true });
  const at = (sheet: string, cell: string) => {
    const { row, col } = wb.getWorksheet(sheet)!.getCell(cell) as unknown as { row: number; col: number };
    return { sheet: hf.getSheetId(sheet)!, row: row - 1, col: col - 1 };
  };

  return {
    value(sheet: string, row: number, col: number): string | number | boolean | null {
      const v = hf.getCellValue({ sheet: hf.getSheetId(sheet)!, row: row - 1, col: col - 1 });
      return v instanceof DetailedCellError ? v.value : v;
    },
    /** Every cell holding a formula error, such as #REF! or #NAME?. */
    errors(): string[] {
      const found: string[] = [];
      for (const ws of wb.worksheets) {
        hf.getSheetValues(hf.getSheetId(ws.name)!).forEach((row, r) => row.forEach((v, c) => {
          if (v instanceof DetailedCellError) found.push(`${ws.name}!${ws.getCell(r + 1, c + 1).address} ${v.value} ${v.message}`);
        }));
      }
      return found;
    },
    /** Runs one check and returns what went wrong, if anything. */
    run(check: ExcelCheck): string[] {
      const problems: string[] = [];
      for (const s of check.set) {
        const target = wb.getWorksheet(s.sheet)!.getCell(s.cell);
        if (target.protection?.locked !== false) problems.push(`${s.sheet}!${s.cell} is locked`);
      }
      hf.batch(() => check.set.forEach((s) => {
        const date = typeof s.value === "string" && /^\d{4}-\d\d-\d\d$/.test(s.value);
        const value = date ? serial(new Date(`${s.value}T00:00:00Z`)) : typeof s.value === "string" ? `'${s.value}` : s.value;
        hf.setCellContents(at(s.sheet, s.cell), value);
      }));
      for (const e of check.expect) {
        const got = hf.getCellValue(at(e.sheet, e.cell)) ?? "";
        const ok = typeof e.value === "number" ? typeof got === "number" && Math.abs(got - e.value) < 0.005 : got === e.value;
        if (!ok) problems.push(`${e.sheet}!${e.cell} is ${JSON.stringify(got instanceof DetailedCellError ? got.value : got)}, expected ${JSON.stringify(e.value)}`);
      }
      return problems;
    },
  };
}
