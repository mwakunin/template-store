// Shared building blocks. Every template is made from these, so a fix here
// reaches all of them.
//
// Formulas stay within what Excel 2016 and Google Sheets both support: no
// macros, XLOOKUP, FILTER or LET.
import ExcelJS from "exceljs";

export type Workbook = ExcelJS.Workbook;
export type Sheet = ExcelJS.Worksheet;
export type CellValue = string | number | Date;

export const COLOR = {
  brand: "FF0F5A3C",
  brandSoft: "FFE4F0EA",
  input: "FFFFF9E0",
  line: "FFCBD6D0",
  ink: "FF17231D",
  muted: "FF5E6E66",
  alert: "FFB3361B",
  alertSoft: "FFFBE6E0",
  white: "FFFFFFFF",
} as const;

export const FORMAT = {
  money: '#,##0.00;[Red]-#,##0.00;"-"',
  /** For printed documents: an empty line stays empty. */
  moneyOrBlank: '#,##0.00;[Red]-#,##0.00;',
  whole: '#,##0;[Red]-#,##0;"-"',
  /** Quantities: 4 and 2.5, not 4.00, and nothing for none. */
  count: "General;[Red]-General;",
  date: "dd mmm yyyy",
  month: "mmm yyyy",
  percent: "0.0%",
  rate: "0.00%",
} as const;

const FONT = "Calibri";
const hair = { style: "thin", color: { argb: COLOR.line } } as const;
export const BOX = { top: hair, left: hair, bottom: hair, right: hair };

export const fill = (argb: string): ExcelJS.Fill => ({ type: "pattern", pattern: "solid", fgColor: { argb } });

export function newWorkbook(): Workbook {
  const wb = new ExcelJS.Workbook();
  // Real values are calculated by Excel in finish.ps1; this covers any app that
  // opens the raw file.
  wb.calcProperties.fullCalcOnLoad = true;
  return wb;
}

export function addSheet(
  wb: Workbook,
  name: string,
  opts: { widths: number[]; tab?: string; landscape?: boolean; freezeRow?: number; freezeCol?: number },
): Sheet {
  const ws = wb.addWorksheet(name, {
    properties: { tabColor: { argb: opts.tab ?? COLOR.brand }, defaultRowHeight: 18 },
    views: [{
      showGridLines: false,
      ...(opts.freezeRow ? { state: "frozen" as const, ySplit: opts.freezeRow, xSplit: opts.freezeCol ?? 0 } : {}),
    }],
    pageSetup: {
      paperSize: 9,
      orientation: opts.landscape ? "landscape" : "portrait",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    },
  });
  opts.widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  return ws;
}

/** The green band at the top of a sheet, and a line saying what it is for. */
export function banner(ws: Sheet, title: string, hint: string, lastCol: number): void {
  for (let c = 1; c <= lastCol; c++) ws.getCell(1, c).fill = fill(COLOR.brand);
  ws.getRow(1).height = 34;
  const t = ws.getCell(1, 2);
  t.value = title;
  t.font = { name: FONT, size: 18, bold: true, color: { argb: COLOR.white } };
  t.alignment = { vertical: "middle" };
  const h = ws.getCell(2, 2);
  h.value = hint;
  h.font = { name: FONT, size: 11, color: { argb: COLOR.muted } };
  h.alignment = { vertical: "middle" };
  ws.getRow(2).height = 24;
}

export function text(
  ws: Sheet,
  ref: string,
  value: ExcelJS.CellValue,
  opts: { bold?: boolean; size?: number; color?: string; align?: "left" | "center" | "right"; wrap?: boolean; format?: string } = {},
): ExcelJS.Cell {
  const cell = ws.getCell(ref);
  cell.value = value;
  cell.font = { name: FONT, size: opts.size ?? 11, bold: opts.bold, color: { argb: opts.color ?? COLOR.ink } };
  cell.alignment = { horizontal: opts.align, vertical: opts.wrap ? "top" : "middle", wrapText: opts.wrap };
  if (opts.format) cell.numFmt = opts.format;
  return cell;
}

/** A cell the customer types in: yellow, bordered and unlocked. */
export function input(ws: Sheet, ref: string, value: CellValue | null = null, format?: string): ExcelJS.Cell {
  const cell = ws.getCell(ref);
  if (value !== null) cell.value = value;
  cell.font = { name: FONT, size: 11, color: { argb: COLOR.ink } };
  cell.fill = fill(COLOR.input);
  cell.border = BOX;
  cell.protection = { locked: false };
  cell.alignment = { vertical: "middle" };
  if (format) cell.numFmt = format;
  return cell;
}

/** A calculated cell: white, bordered and locked. */
export function calc(
  ws: Sheet,
  ref: string,
  formula: string,
  format: string = FORMAT.money,
  opts: { bold?: boolean; soft?: boolean; color?: string; align?: "left" | "center" | "right" } = {},
): ExcelJS.Cell {
  const cell = ws.getCell(ref);
  cell.value = { formula } as ExcelJS.CellFormulaValue;
  cell.font = { name: FONT, size: 11, bold: opts.bold, color: { argb: opts.color ?? COLOR.ink } };
  cell.border = BOX;
  cell.numFmt = format;
  cell.alignment = { vertical: "middle", horizontal: opts.align };
  if (opts.soft) cell.fill = fill(COLOR.brandSoft);
  return cell;
}

/** How many lines a heading needs once Excel wraps it, a little on the safe side. */
function linesIn(label: string, width: number): number {
  let lines = 1, used = 0;
  for (const { length } of label.split(" ")) {
    if (used && used + 1 + length > width - 1) { lines++; used = length; } else used += length + (used ? 1 : 0);
  }
  return lines;
}

export function headers(ws: Sheet, row: number, firstCol: number, labels: string[]): void {
  labels.forEach((label, i) => {
    const cell = ws.getCell(row, firstCol + i);
    cell.value = label;
    cell.font = { name: FONT, size: 11, bold: true, color: { argb: COLOR.white } };
    cell.fill = fill(COLOR.brand);
    cell.border = BOX;
    cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
  });
  ws.getRow(row).height = Math.max(32, ...labels.map((label, i) => 16 * linesIn(label, ws.getColumn(firstCol + i).width ?? 10)));
}

export function choose(ws: Sheet, range: string, list: string, help?: string): void {
  addValidation(ws, range, {
    type: "list",
    allowBlank: true,
    formulae: [list],
    showErrorMessage: true,
    errorTitle: "Pick from the list",
    error: help ?? "Choose one of the options in the drop-down list.",
  });
}

export function onlyDates(ws: Sheet, range: string): void {
  addValidation(ws, range, {
    type: "date",
    operator: "greaterThan",
    allowBlank: true,
    formulae: [new Date(Date.UTC(2015, 0, 1))],
    showErrorMessage: true,
    errorTitle: "Type a date",
    error: "Type the date like 15/1/2027.",
  });
}

/** `note` pops up beside a cell when it is picked. */
export function onlyAmounts(ws: Sheet, range: string, note?: string): void {
  addValidation(ws, range, {
    ...(note ? { showInputMessage: true, promptTitle: "Before you type", prompt: note } : {}),
    type: "decimal",
    operator: "greaterThanOrEqual",
    allowBlank: true,
    formulae: [0],
    showErrorMessage: true,
    errorTitle: "Type an amount",
    error: "Type a number that is not below zero, without KES or letters.",
  });
}

/** For a list of names the reports add up by: a repeated name would be counted twice. */
export function onlyOnce(ws: Sheet, col: string, first: number, last: number): void {
  addValidation(ws, `${col}${first}:${col}${last}`, {
    type: "custom",
    allowBlank: true,
    formulae: [`COUNTIF($${col}$${first}:$${col}$${last},${col}${first})=1`],
    showErrorMessage: true,
    errorTitle: "Already in the list",
    error: "This name is already in the list. Use each name once.",
  });
}

function addValidation(ws: Sheet, range: string, rule: ExcelJS.DataValidation): void {
  // exceljs supports ranges here but leaves this out of its types.
  (ws as unknown as { dataValidations: { add(r: string, v: ExcelJS.DataValidation): void } }).dataValidations.add(range, rule);
}

/** Red text in a cell that is not empty: used for the "Fix this" columns. */
export function warnWhenFilled(ws: Sheet, range: string, firstCell: string): void {
  ws.addConditionalFormatting({
    ref: range,
    rules: [{
      type: "expression",
      priority: 1,
      formulae: [`LEN(${firstCell})>0`],
      style: { font: { bold: true, color: { argb: COLOR.alert } }, fill: { type: "pattern", pattern: "solid", bgColor: { argb: COLOR.alertSoft } } },
    }],
  });
}

/**
 * Locks everything except the yellow cells, with no password: it stops a
 * formula being typed over by accident, and the owner can still turn it off.
 */
export async function protect(ws: Sheet): Promise<void> {
  await ws.protect("", {
    selectLockedCells: true,
    selectUnlockedCells: true,
    formatColumns: true,
    formatRows: true,
    formatCells: true,
    autoFilter: true,
    sort: true,
  });
}

export interface Guide {
  title: string;
  what: string;
  steps: string[];
  notes: string[];
  sheets: [name: string, what: string][];
  version: string;
  paid: boolean;
}

export async function startSheet(wb: Workbook, guide: Guide): Promise<void> {
  const ws = addSheet(wb, "Start here", { widths: [3, 26, 86, 3] });
  banner(ws, guide.title, guide.what, 4);
  let r = 4;
  const section = (label: string) => {
    text(ws, `B${r}`, label, { bold: true, size: 13, color: COLOR.brand });
    r += 1;
  };
  const line = (left: string, right: string, bold = false) => {
    text(ws, `B${r}`, left, { bold, wrap: true });
    text(ws, `C${r}`, right, { wrap: true });
    const lines = Math.ceil(right.length / 92);
    ws.getRow(r).height = lines > 1 ? 4 + 15 * lines : 19;
    r += 1;
  };

  section("How to use it");
  guide.steps.forEach((s, i) => line(`Step ${i + 1}`, s, true));
  r += 1;
  section("What each sheet is for");
  guide.sheets.forEach(([name, what]) => line(name, what, true));
  r += 1;
  section("Colours");
  input(ws, `B${r}`).value = "Yellow";
  text(ws, `C${r}`, "Type here.");
  ws.getCell(`B${r}`).protection = { locked: true };
  r += 1;
  text(ws, `B${r}`, "White or green").border = BOX;
  text(ws, `C${r}`, "Worked out for you. These cells are locked so they aren't typed over by mistake (Review > Unprotect Sheet, no password).");
  ws.getCell(`C${r}`).alignment = { wrapText: true, vertical: "top" };
  ws.getRow(r).height = 34;
  r += 2;
  section("Good to know");
  guide.notes.forEach((n) => line("", n));
  r += 1;
  line("Version", guide.version);
  await protect(ws);
}

export async function licenceSheet(wb: Workbook, paid: boolean): Promise<void> {
  const ws = addSheet(wb, "Licence", { widths: [3, 104, 3], tab: COLOR.muted });
  banner(ws, "Licence", "What you may do with this file.", 3);
  const lines = paid
    ? [
        "You may use this file in one business, with as many staff as you like.",
        "You may change it to suit that business and keep copies as backups.",
        "You may not sell it, give it away, or share it outside that business, changed or not.",
        "You get free updates for 12 months from the day you bought it.",
      ]
    : [
        "This file is free to use in any business.",
        "You may change it to suit you.",
        "You may not sell it. To share it, please send people to our website so they get the newest version.",
      ];
  [...lines, "This file is a tool, not tax, legal or accounting advice. Check important figures with your accountant or KRA before you rely on them."]
    .forEach((l, i) => {
      text(ws, `B${4 + i}`, `${i + 1}.  ${l}`, { wrap: true });
      ws.getRow(4 + i).height = l.length > 105 ? 34 : 20;
    });
  await protect(ws);
}

/** Excel stores plain dates; building them in UTC keeps the day from shifting. */
export const day = (y: number, m: number, d: number): Date => new Date(Date.UTC(y, m - 1, d));

export const column = (n: number): string => {
  let s = "";
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
};

/** One "type this, expect that" test, run in real Excel by finish.ps1. */
export interface ExcelCheck {
  name: string;
  set: { sheet: string; cell: string; value: string | number }[];
  expect: { sheet: string; cell: string; value: number | string }[];
}

export interface Template {
  slug: string;
  /** `demo` fills in a made-up business, for the previews and the total checks. */
  build(opts: { demo: boolean; version: string }): Promise<Workbook>;
  /** Run against the blank file. */
  checks: ExcelCheck[];
  /** Run against the demo file. */
  demoChecks: ExcelCheck[];
  /** Sheets pictured in the store, from the demo file. */
  preview: string[];
}
