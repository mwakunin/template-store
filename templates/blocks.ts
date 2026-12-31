// Tables, setup sheets and monthly reports, shared by the payroll register and
// the industry packs.
//
// Each one is described once, at the top of its template. The formulas, the
// checks and the drawing code all take their cell addresses from that
// description, so moving a column can't leave a formula pointing at the old one.
import {
  addSheet, banner, calc, choose, COLOR, column, day, FORMAT, headers, input, onlyAmounts, onlyDates, onlyOnce, protect, text,
  warnWhenFilled, type CellValue, type Sheet, type Workbook,
} from "./kit";

export const NOT_PAID = "Not paid yet";
export const PAID_BY = ["Cash", "M-Pesa", "Bank", "Card"] as const;
export const quoted = (options: readonly string[]): string => `"${options.join(",")}"`;
const sheetRef = (name: string) => (/^[A-Za-z]+$/.test(name) ? name : `'${name}'`);

// --- Tables ---------------------------------------------------------------

export interface Col {
  key: string;
  label: string;
  width: number;
  /** "calc" is worked out; everything else is typed in. "code" keeps leading zeros. */
  kind: "date" | "text" | "code" | "money" | "count" | "pick" | "calc";
  /** For "pick": a range, or options already quoted. */
  list?: string | (() => string);
  help?: string;
  /** For an amount: a reminder that pops up when the cell is picked. */
  note?: string;
  /** For "calc": the formula for row r. */
  f?: (r: number) => string;
  /** For a typed column: what the cell shows until someone types over it. */
  start?: (r: number) => string;
  format?: string;
  /** Red when it says something. */
  warn?: boolean;
  bold?: boolean;
  /** Workings the customer doesn't need to see. */
  hidden?: boolean;
}
export type Line = Record<string, CellValue | null | undefined>;

/**
 * Empty lines cost Excel almost nothing, but they make the test engine slow. So
 * tests and previews use short tables; finish.ps1 checks the full-length files.
 */
export const tableRows = (rows: number): number => Math.min(rows, Number(process.env.TEMPLATE_ROWS ?? Infinity));

export class Table {
  readonly rows: number;
  readonly last: number;
  constructor(readonly sheet: string, rows: number, readonly cols: Col[], readonly first = 5) {
    this.rows = tableRows(rows);
    this.last = first + this.rows - 1;
  }
  letter(key: string): string {
    const i = this.cols.findIndex((c) => c.key === key);
    if (i < 0) throw new Error(`${this.sheet} has no column "${key}"`);
    return column(2 + i);
  }
  /** One cell, for formulas on the same sheet. */
  at(key: string, r: number): string { return `$${this.letter(key)}${r}`; }
  /** The whole column, for formulas on any sheet. */
  all(key: string): string { const c = this.letter(key); return `${sheetRef(this.sheet)}!$${c}$${this.first}:$${c}$${this.last}`; }
  /** The rows over row r. It starts at the heading so the first row has something to look at. */
  above(key: string, r: number): string { const c = this.letter(key); return `$${c}$${this.first - 1}:$${c}${r - 1}`; }
  /** The rows under row r. It ends one past the table so the last row has something to look at. */
  below(key: string, r: number): string { const c = this.letter(key); return `$${c}$${r + 1}:$${c}$${this.last + 1}`; }
  /** The first row down to row r. */
  upTo(key: string, r: number): string { const c = this.letter(key); return `$${c}$${this.first}:$${c}${r}`; }
  /** For checks. Line 1 is the first one. */
  cell(key: string, line: number): { sheet: string; cell: string } { return { sheet: this.sheet, cell: `${this.letter(key)}${this.first + line - 1}` }; }
  /** Finds `value` in one column and gives what is beside it in another. */
  find(value: string, by: string, give: string, otherwise = "0"): string {
    return `IFERROR(INDEX(${this.all(give)},MATCH(${value},${this.all(by)},0)),${otherwise})`;
  }
  /** A check's typed cells for one line. */
  type(line: number, values: Record<string, string | number>): { sheet: string; cell: string; value: string | number }[] {
    return Object.entries(values).map(([key, value]) => ({ ...this.cell(key, line), value }));
  }

  draw(wb: Workbook, o: { title: string; hint: string; data?: Line[]; tab?: string; freezeCol?: number; printTitles?: boolean }): Sheet {
    const ws = addSheet(wb, this.sheet, {
      widths: [3, ...this.cols.map((c) => c.width)], landscape: true, freezeRow: this.first - 1, freezeCol: o.freezeCol, tab: o.tab,
    });
    banner(ws, o.title, o.hint, this.cols.length + 1);
    headers(ws, this.first - 1, 2, this.cols.map((c) => c.label));
    this.cols.forEach((c, i) => {
      const letter = column(2 + i);
      const range = `${letter}${this.first}:${letter}${this.last}`;
      const format = c.format ?? { date: FORMAT.date, money: FORMAT.moneyOrBlank, count: FORMAT.count, calc: FORMAT.moneyOrBlank, text: undefined, code: "@", pick: undefined }[c.kind];
      for (let n = 0; n < this.rows; n++) {
        const r = this.first + n;
        const ref = `${letter}${r}`;
        if (c.kind === "calc") calc(ws, ref, c.f!(r), format, { bold: c.bold, soft: c.bold });
        else {
          const typed = o.data?.[n]?.[c.key];
          const cell = input(ws, ref, typed ?? null, format);
          if (c.start && typed === undefined) cell.value = { formula: c.start(r) } as never;
        }
      }
      if (c.kind === "date") onlyDates(ws, range);
      if (c.kind === "money" || c.kind === "count") onlyAmounts(ws, range, c.note);
      if (c.kind === "pick") choose(ws, range, typeof c.list === "function" ? c.list() : c.list!, c.help);
      if (c.warn) warnWhenFilled(ws, range, `${letter}${this.first}`);
      if (c.hidden) ws.getColumn(2 + i).hidden = true;
    });
    ws.pageSetup.printTitlesRow = `${this.first - 1}:${this.first - 1}`;
    ws.autoFilter = `B${this.first - 1}:${column(this.cols.length + 1)}${this.last}`;
    return ws;
  }
}

/** True when `ref` is empty or isn't in the list. */
export const notIn = (list: string, ref: string): string => `ISERROR(MATCH(IF(${ref}="","#",${ref}),${list},0))`;

/** The "Fix this" column: quiet on an empty line, then the first rule that is true. */
export function fixCol(table: () => Table, rules: (r: number) => [when: string, say: string][], width = 26): Col {
  return {
    key: "fix", label: "Fix this", width, kind: "calc", format: "@", warn: true,
    f: (r) => {
      const t = table();
      const typed = t.cols.filter((c) => c.kind !== "calc").map((c) => `${t.at(c.key, r)}=""`);
      return `IF(AND(${typed.join(",")}),"",${rules(r).reduceRight((rest, [when, say]) => `IF(${when},"${say}",${rest})`, '""')})`;
    },
  };
}

// --- Setup ------------------------------------------------------------------

export interface Field {
  key: string;
  label: string;
  value?: CellValue | null;
  demo?: CellValue;
  /** A formula the customer may type over. */
  formula?: string | (() => string);
  format?: string;
  list?: string;
  kind?: "date" | "amount";
}
export interface Group { key: string; label: string; rows: number; names: readonly string[] }
export interface List {
  key: string;
  label: string;
  rows: number;
  names: readonly string[];
  demo?: readonly string[];
  width?: number;
  extra?: { label: string; values: readonly CellValue[]; demo?: readonly CellValue[]; list?: string; format?: string; width?: number };
}

/** True when row r of a Setup column repeats a name between `first` and it. */
export const repeats = (col: string, first: number, r: number): string => `COUNTIF(Setup!$${col}$${first}:$${col}$${r},Setup!$${col}$${r}&"")>1`;

/** Names, dates, cost categories and drop-down lists, all on one sheet. */
export class Setup {
  readonly sheet = "Setup";
  private static readonly TOP = 6;
  constructor(readonly fields: Field[], readonly groups: Group[] = [], readonly lists: List[] = [], readonly notes: string[] = []) {}

  private fieldRow(key: string): number {
    const i = this.fields.findIndex((f) => f.key === key);
    if (i < 0) throw new Error(`Setup has no "${key}"`);
    return 4 + i;
  }
  ref(key: string): string { return `Setup!$C$${this.fieldRow(key)}`; }
  cell(key: string): { sheet: string; cell: string } { return { sheet: this.sheet, cell: `C${this.fieldRow(key)}` }; }

  groupRows(key: string): number[] {
    let r = Setup.TOP;
    for (const g of this.groups) {
      if (g.key === key) return Array.from({ length: g.rows }, (_, i) => r + i);
      r += g.rows;
    }
    throw new Error(`Setup has no group "${key}"`);
  }
  categories(): string { return `Setup!$F$${Setup.TOP}:$F$${Setup.TOP + this.groups.reduce((t, g) => t + g.rows, 0) - 1}`; }
  /** Text for a formula that is true when a category repeats one over it. */
  categoryRepeats(row: number): string { return repeats("F", Setup.TOP, row); }
  groupRange(key: string): string { const rows = this.groupRows(key); return `Setup!$F$${rows[0]}:$F$${rows.at(-1)}`; }

  private listCol(key: string): number {
    let c = this.groups.length ? 8 : 5;
    for (const l of this.lists) {
      if (l.key === key) return c;
      c += l.extra ? 3 : 2;
    }
    throw new Error(`Setup has no list "${key}"`);
  }
  list(key: string): string {
    const l = this.lists.find((x) => x.key === key)!;
    const c = column(this.listCol(key));
    return `Setup!$${c}$${Setup.TOP}:$${c}$${Setup.TOP + l.rows - 1}`;
  }
  listExtra(key: string): string {
    const l = this.lists.find((x) => x.key === key)!;
    const c = column(this.listCol(key) + 1);
    return `Setup!$${c}$${Setup.TOP}:$${c}$${Setup.TOP + l.rows - 1}`;
  }
  /** Text for a formula that is true when line i of a list repeats a line over it. */
  listRepeats(key: string, i: number): string { const c = column(this.listCol(key)); return repeats(c, Setup.TOP, Setup.TOP + i); }
  /** The name on line i, or nothing if it repeats a line over it: a report adds up by name, so it would count twice. */
  listName(key: string, i: number): string { return `IF(${this.listRepeats(key, i)},"",${this.listItem(key, i)}&"")`; }
  listItem(key: string, i: number): string { return `Setup!$${column(this.listCol(key))}$${Setup.TOP + i}`; }
  listItemExtra(key: string, i: number): string { return `Setup!$${column(this.listCol(key) + 1)}$${Setup.TOP + i}`; }
  listCell(key: string, i: number): { sheet: string; cell: string } { return { sheet: this.sheet, cell: `${column(this.listCol(key))}${Setup.TOP + i}` }; }

  /** True when a date is missing from the 12 months this file covers. */
  outsideYear(ref: string): string { return `OR(${ref}<${this.ref("start")},${ref}>=EDATE(${this.ref("start")},12))`; }

  async draw(wb: Workbook, demo: boolean): Promise<void> {
    const widths = [3, 40, 30, 3];
    if (this.groups.length) widths.push(16, 36, 3);
    for (const l of this.lists) widths.push(l.width ?? 28, ...(l.extra ? [l.extra.width ?? 16] : []), 3);
    const ws = addSheet(wb, this.sheet, { widths, landscape: true });
    banner(ws, "Setup", "Fill this in once, before you start.", widths.length);
    this.fields.forEach((f) => {
      const r = this.fieldRow(f.key);
      text(ws, `B${r}`, f.label, { bold: true });
      const cell = input(ws, `C${r}`, demo ? f.demo ?? f.value ?? null : f.value ?? null, f.format);
      if (f.formula && !(demo && f.demo !== undefined)) cell.value = { formula: typeof f.formula === "function" ? f.formula() : f.formula } as never;
      cell.alignment = { horizontal: "right", vertical: "middle" };
      if (f.kind === "date") onlyDates(ws, `C${r}`);
      if (f.kind === "amount") onlyAmounts(ws, `C${r}`);
      if (f.list) choose(ws, `C${r}`, f.list);
    });
    this.notes.forEach((n, i) => {
      const r = 5 + this.fields.length + i * 2;
      ws.mergeCells(`B${r}:C${r + 1}`);
      text(ws, `B${r}`, n, { color: COLOR.muted, wrap: true });
    });
    if (this.groups.length) {
      headers(ws, Setup.TOP - 1, 5, ["Kind", "Category"]);
      for (const g of this.groups) {
        this.groupRows(g.key).forEach((r, i) => {
          text(ws, `E${r}`, g.label, { color: COLOR.muted });
          input(ws, `F${r}`, g.names[i] ?? null);
        });
      }
      onlyOnce(ws, "F", Setup.TOP, Setup.TOP + this.groups.reduce((t, g) => t + g.rows, 0) - 1);
    }
    for (const l of this.lists) {
      const c = this.listCol(l.key);
      headers(ws, Setup.TOP - 1, c, [l.label, ...(l.extra ? [l.extra.label] : [])]);
      const names = demo && l.demo ? l.demo : l.names;
      const extras = l.extra ? (demo && l.extra.demo ? l.extra.demo : l.extra.values) : [];
      for (let i = 0; i < l.rows; i++) {
        input(ws, `${column(c)}${Setup.TOP + i}`, names[i] ?? null);
        if (l.extra) input(ws, `${column(c + 1)}${Setup.TOP + i}`, extras[i] ?? null, l.extra.format);
      }
      onlyOnce(ws, column(c), Setup.TOP, Setup.TOP + l.rows - 1);
      if (l.extra?.list) choose(ws, `${column(c + 1)}${Setup.TOP}:${column(c + 1)}${Setup.TOP + l.rows - 1}`, l.extra.list);
    }
    await protect(ws);
  }
}

export const startField = (): Field => ({ key: "start", label: "First month of your year", value: day(2027, 1, 1), format: FORMAT.month, kind: "date" });
/** Balances and alerts count from this date, so a check can fix it. */
export const todayField = (demo: Date): Field => ({ key: "today", label: "Today's date (changes by itself)", formula: "TODAY()", demo, format: FORMAT.date, kind: "date" });

// --- Costs --------------------------------------------------------------------

export const RUNNING_COSTS = [
  "Rent", "Salaries and wages", "NSSF and Housing Levy, employer", "Electricity and water", "Transport and fuel", "Airtime and internet",
  "Repairs", "Advertising", "Licences and permits", "Insurance", "Professional fees", "M-Pesa and bank charges", "Loan interest", "Other running costs",
] as const;
export const NOT_COSTS = ["Owner took money out", "Loan repaid (not interest)", "Equipment bought", "KRA taxes paid"] as const;
export const costGroups = (running: readonly string[] = RUNNING_COSTS): Group[] => [
  { key: "running", label: "Running cost", rows: 18, names: running },
  { key: "other", label: "Not a cost", rows: 6, names: NOT_COSTS },
];

/** `later` asks when an unpaid cost was paid, for a pack that checks the till each day. */
export function expensesTable(setup: Setup, o: { rows?: number; extra?: Col[]; later?: boolean } = {}): Table {
  const t: Table = new Table("Expenses", o.rows ?? 1_000, [
    { key: "date", label: "Date", width: 14, kind: "date" },
    { key: "to", label: "Paid to", width: 26, kind: "text" },
    { key: "what", label: "What for", width: 32, kind: "text" },
    { key: "cat", label: "Category", width: 32, kind: "pick", list: setup.categories(), help: "Choose a category from the list. You can change the list on the Setup sheet." },
    ...(o.extra ?? []),
    { key: "etims", label: "eTIMS invoice no.", width: 18, kind: "code" },
    { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
    { key: "paid", label: "Paid by", width: 14, kind: "pick", list: quoted([...PAID_BY, NOT_PAID]) },
    ...(o.later ? laterCols(PAID_BY) : []),
    fixCol(() => t, (r) => [
      [`${t.at("date", r)}=""`, "Add the date"],
      [setup.outsideYear(t.at("date", r)), "Date is outside your year"],
      [`${t.at("cat", r)}=""`, "Pick a category"],
      [notIn(setup.categories(), t.at("cat", r)), "Category not on Setup"],
      [`${t.at("amount", r)}=""`, "Add the amount"],
      [`${t.at("paid", r)}=""`, "Pick how it was paid"],
      ...(o.later ? laterRules(t, r, "paid") : []),
    ]),
    // Zero for a line that isn't a cost, such as money the owner took out.
    workingCol("cost", (r) => `IF(${notIn(setup.groupRange("running"), t.at("cat", r))},0,N(${t.at("amount", r)}))`),
  ]);
  return t;
}

/**
 * For a line marked "Not paid yet": the day the money moved in the end. Changing
 * "Not paid yet" to Cash instead would put it in the till on the first day.
 */
export const laterCols = (ways: readonly string[]): Col[] => [
  { key: "laterOn", label: "If paid later, the date", width: 14, kind: "date" },
  { key: "laterBy", label: "Paid later by", width: 13, kind: "pick", list: quoted(ways) },
];
export const laterRules = (t: Table, r: number, how: string): [string, string][] => [
  [`AND(${t.at("laterOn", r)}&${t.at("laterBy", r)}<>"",${t.at(how, r)}<>"${NOT_PAID}")`, `Paid later is for ${NOT_PAID}`],
  [`(${t.at("laterOn", r)}="")<>(${t.at("laterBy", r)}="")`, "Add the later date and how"],
  [`AND(${t.at("laterOn", r)}<>"",${t.at("laterOn", r)}<${t.at("date", r)})`, "Paid later is before the date"],
];
/** What was paid later, on the day in `date` and in the way in `way`. */
export const paidLater = (t: Table, amount: string, how: string, date: string, way: string): string =>
  `SUMIFS(${t.all(amount)},${t.all(how)},"${NOT_PAID}",${t.all("laterOn")},${date},${t.all("laterBy")},${way})`;

export const EXPENSES_HINT = "One line for each cost. Write the eTIMS invoice number whenever you get one.";

// --- Monthly reports ------------------------------------------------------------

export type ReportLine =
  | { heading: string }
  | {
      key: string;
      label: string;
      /** The formula for one month. `m` is the column; the month's first day is in row 5. */
      f: (m: string) => string;
      /** The label comes from a cell instead, such as a category on Setup. */
      labelRef?: string;
      strong?: boolean;
      format?: string;
      /** What the year column shows. The default adds the months up. */
      year?: "sum" | "none" | ((c: string) => string);
    };

export class Report {
  private readonly at = new Map<string, number>();
  readonly lastRow: number;
  constructor(readonly sheet: string, readonly lines: ReportLine[], first = 6) {
    let r = first;
    for (const l of lines) {
      // A heading gets an empty row over it, except at the top.
      if ("heading" in l && r > first) r += 1;
      this.at.set("heading" in l ? `#${l.heading}` : l.key, r);
      r += 1;
    }
    this.lastRow = r - 1;
  }
  row(key: string): number {
    const r = this.at.get(key);
    if (!r) throw new Error(`${this.sheet} has no line "${key}"`);
    return r;
  }
  /** Month 0 to 11; 12 is the year. */
  cell(key: string, month: number): { sheet: string; cell: string } { return { sheet: this.sheet, cell: `${column(3 + month)}${this.row(key)}` }; }
  ref(key: string, m: string): string { return `${m}${this.row(key)}`; }
  /** Adds up every line from one to another. */
  sum(from: string, to: string, m: string): string { return `SUM(${m}${this.row(from)}:${m}${this.row(to)})`; }

  async draw(wb: Workbook, o: { title: string; hint: string; start: string; tables?: Table[]; labelWidth?: number }): Promise<Sheet> {
    const ws = addSheet(wb, this.sheet, { widths: [3, o.labelWidth ?? 40, ...Array(12).fill(12.5), 14], landscape: true, freezeRow: 5, freezeCol: 2 });
    ws.pageSetup.fitToHeight = 1; // the whole year on one page
    banner(ws, o.title, o.hint, 15);
    if (o.tables?.length) fixCount(ws, "C3", o.tables);
    headers(ws, 5, 2, ["", ...Array(12).fill(""), "Year"]);
    for (let m = 0; m < 12; m++) {
      const c = ws.getCell(5, 3 + m);
      c.value = { formula: `EDATE(${o.start},${m})` } as never;
      c.numFmt = FORMAT.month;
    }
    for (const l of this.lines) {
      if ("heading" in l) { text(ws, `B${this.row(`#${l.heading}`)}`, l.heading, { bold: true, color: COLOR.brand }); continue; }
      const r = this.row(l.key);
      const format = l.format ?? FORMAT.whole;
      if (l.labelRef) calc(ws, `B${r}`, `${l.labelRef}&""`, "@");
      else text(ws, `B${r}`, l.label, { bold: l.strong });
      for (let m = 0; m < 12; m++) calc(ws, `${column(3 + m)}${r}`, l.f(column(3 + m)), format, { bold: l.strong, soft: l.strong });
      if (l.year === "none") continue;
      calc(ws, `O${r}`, typeof l.year === "function" ? l.year("O") : `SUM(C${r}:N${r})`, format, { bold: true, soft: l.strong });
    }
    return ws;
  }
}

/** Rules for a date column in a table that covers the 12 months on Setup. */
export const dateRules = (setup: Setup, t: Table, r: number, key = "date"): [string, string][] => [
  [`${t.at(key, r)}=""`, "Add the date"],
  [setup.outsideYear(t.at(key, r)), "Date is outside your year"],
];

/** The lines of `t` dated in the month at the top of column m. */
export const inMonth = (t: Table, m: string, key = "date"): string => `${t.all(key)},">="&${m}$5,${t.all(key)},"<"&EDATE(${m}$5,1)`;

/** One report line for each category in a Setup group. A name used twice counts in its first line only. */
export function categoryLines(setup: Setup, group: string, expenses: Table): ReportLine[] {
  return setup.groupRows(group).map((row, i) => {
    const c = `Setup!$F$${row}`;
    return { key: `${group}${i}`, label: "", labelRef: c, f: (m) => `IF(OR(${c}="",${setup.categoryRepeats(row)}),0,SUMIFS(${expenses.all("amount")},${expenses.all("cat")},${c},${inMonth(expenses, m)}))` };
  });
}

/** A red line at the top of a report while any "Fix this" column has something in it. */
export function fixCount(ws: Sheet, ref: string, tables: Table[]): void {
  const count = tables.map((t) => `SUMPRODUCT(--(LEN(${t.all("fix")})>0))`).join("+");
  const names = tables.map((t) => t.sheet).join(", ").replace(/, ([^,]*)$/, " and $1");
  calc(ws, ref, `IF(${count}=0,"","Fix these lines first: "&(${count})&". Look for red text in the last column of ${names}.")`, "@", { bold: true, color: COLOR.alert }).border = {};
}

/** A sentence built by a formula, with no box round it. */
export function say(ws: Sheet, ref: string, formula: string, o: { bold?: boolean; color?: string } = {}): void {
  calc(ws, ref, formula, "@", { bold: o.bold, color: o.color ?? COLOR.muted }).border = {};
}

// --- Prices that change -------------------------------------------------------------

/**
 * One line for each change of price, or of pack size, with the day it starts. A
 * sale takes the value that held on its own date, so a change never rewrites it.
 * An empty value in a line means that one stays as it was.
 */
export function changesTable(setup: Setup, o: { label: string; list: () => string; from: string; values: Pick<Col, "key" | "label" | "kind">[] }): Table {
  const t: Table = new Table("Price changes", 500, [
    { key: "date", label: "From this day", width: 14, kind: "date" },
    { key: "item", label: o.label, width: 38, kind: "pick", list: o.list, help: `Add it on the ${o.from} sheet first.` },
    ...o.values.map((v): Col => ({ width: 17, ...v })),
    fixCol(() => t, (r) => [
      ...dateRules(setup, t, r),
      [notIn(o.list(), t.at("item", r)), `Pick from ${o.from}`],
      [`COUNT(${o.values.map((v) => t.at(v.key, r)).join(",")})=0`, "Add what changed"],
    ]),
    workingCol("when", (r) => `N(${t.at("date", r)})`),
    // The day the next change of the same thing starts. Of two on one day, the lower line counts.
    ...o.values.map(({ key }) => workingCol(`${key}Until`, (r) =>
      `IF(OR(${t.at(key, r)}="",${t.at("when", r)}=0),0,IF(COUNTIFS(${t.below("item", r)},${t.at("item", r)},${t.below("when", r)},${t.at("when", r)},${t.below(key, r)},"<>")>0,${t.at("when", r)},100000-SUMPRODUCT(MAX((${t.all("item")}=${t.at("item", r)})*(${t.all("when")}>${t.at("when", r)})*(${t.all(key)}<>"")*(100000-${t.all("when")})))))`)),
  ]);
  return t;
}
/** What `key` was for `item` on `date`, or `start` if it hadn't changed by then. */
export function asOf(changes: Table, key: string, item: string, date: string, start: string): string {
  const held = `${changes.all("item")},${item},${changes.all("when")},"<="&N(${date}),${changes.all(`${key}Until`)},">"&N(${date})`;
  return `IF(COUNTIFS(${held})=0,${start},SUMIFS(${changes.all(key)},${held}))`;
}
/** Pops up on a starting price. */
export const changeNote = "If this changes later, don't type over it: past lines would change too. Add a line on Price changes, with the day it starts.";

// --- Batches and expiry -------------------------------------------------------------

export const workingCol = (key: string, f: (r: number) => string): Col => ({ key, label: "Working", width: 10, kind: "calc", format: FORMAT.count, hidden: true, f });

/** For a table whose lines bring stock in: what came of the same item before, by date and then by line. */
export function arrivalCols(table: () => Table): Col[] {
  const at = (k: string, r: number) => table().at(k, r);
  const all = (k: string) => table().all(k);
  const above = (k: string, r: number) => table().above(k, r);
  return [
    // Zero when the date is empty. An empty cell would match nothing.
    workingCol("when", (r) => `N(${at("date", r)})`),
    workingCol("before", (r) => `IF(${at("item", r)}="",0,SUMIFS(${all("units")},${all("item")},${at("item", r)},${all("when")},"<"&${at("when", r)})+SUMIFS(${above("units", r)},${above("item", r)},${at("item", r)},${above("when", r)},${at("when", r)}))`),
  ];
}

/** Deliveries of one item that a batch's formula can look back over: about two a week for a year. */
const ARRIVALS = 100;
/** Most items come once a month or less. Looking back over fewer keeps a full file quick to type in. */
const FEW = 12;
const NO_EXPIRY = 9e11;

/**
 * For a table whose lines bring stock in, with "date", "item", "expiry" and
 * "units": what is left of each batch if the earliest expiry is always used
 * first, out of what was on the shelf at the time.
 *
 * Take a batch and all that expire before it. They are always used first, so
 * what is left of them ("held") is what came less what went. But when they had
 * run out, what went came from other batches, and a later delivery must not be
 * charged for it. So add back the most that had ever gone beyond what had come
 * ("extra"). The batch's own share is what is held up to it, less what is held
 * by those that expire before it.
 */
export function batchCols(table: () => Table, gone: { all: (r: number) => string; before: (r: number, day: string) => string }, today: string, alertDays: string): { remain: Col; hidden: Col[]; rules: (r: number) => [string, string][] } {
  const at = (k: string, r: number) => table().at(k, r);
  const all = (k: string) => table().all(k);
  const above = (k: string, r: number) => table().above(k, r);
  const same = (r: number) => `${all("item")},${at("item", r)}`;
  const upToMine = (r: number) => `${same(r)},${all("key")},"<="&${at("key", r)}`;
  const extra = (r: number, deliveries: number) => {
    const each = `{${Array.from({ length: deliveries }, (_, i) => i + 1).join(",")}}`;
    return `SUMPRODUCT(MAX(SUMIFS(${all("goneBy")},${same(r)},${all("nth")},${each})-SUMIFS(${all("units")},${upToMine(r)},${all("nth")},"<"&${each})))`;
  };
  return {
    remain: {
      key: "remain", label: "Still in stock", width: 11, kind: "calc", format: FORMAT.count, bold: true,
      f: (r) => `IF(OR(${at("units", r)}=0,${at("expiry", r)}=""),0,ROUND(${at("held", r)}-SUMPRODUCT(MAX((${all("item")}=${at("item", r)})*(${all("key")}<${at("key", r)})*${all("held")})),4))`,
    },
    hidden: [
      ...arrivalCols(table),
      // The order they came in: 1 is the item's first delivery.
      workingCol("nth", (r) => `IF(${at("units", r)}=0,0,1+COUNTIFS(${same(r)},${all("when")},"<"&${at("when", r)},${all("units")},">0")+COUNTIFS(${above("item", r)},${at("item", r)},${above("when", r)},${at("when", r)},${above("units", r)},">0"))`),
      workingCol("goneBy", (r) => `IF(${at("units", r)}=0,0,${gone.before(r, at("when", r))})`),
      // The order they expire in. The line number settles a tie.
      workingCol("key", (r) => `IF(${at("units", r)}=0,0,IF(${at("expiry", r)}="",${NO_EXPIRY},${at("expiry", r)}*10000+ROW()))`),
      // 1 when something that came before expires after. Without one, nothing needs adding back.
      workingCol("jumps", (r) => `IF(${at("units", r)}=0,0,IF(COUNTIFS(${same(r)},${all("nth")},"<"&${at("nth", r)},${all("key")},">"&${at("key", r)})>0,1,0))`),
      workingCol("held", (r) => `IF(${at("units", r)}=0,0,MAX(0,SUMIFS(${all("units")},${upToMine(r)})-${gone.all(r)}+IF(SUMIFS(${all("jumps")},${upToMine(r)})=0,0,IF(COUNTIFS(${same(r)},${all("nth")},">${FEW}")=0,${extra(r, FEW)},${extra(r, ARRIVALS)}))))`),
      workingCol("soon", (r) => `IF(${at("remain", r)}=0,0,IF(${at("expiry", r)}<=${today}+${alertDays},1,0))`),
      workingCol("rank", (r) => `IF(${at("soon", r)}=0,0,1+SUMIFS(${all("soon")},${all("expiry")},"<"&${at("expiry", r)})+SUMIFS(${above("soon", r)},${above("expiry", r)},${at("expiry", r)}))`),
    ],
    rules: (r) => [
      [`${at("goneBy", r)}>${at("before", r)}`, "Used before it came? Check dates"],
      [`${at("nth", r)}>${ARRIVALS}`, `Over ${ARRIVALS} deliveries of this item`],
    ],
  };
}

/** The batches that have expired or soon will, earliest first. `source` also needs "batch" and "each". */
export function expiringTable(source: () => Table, today: string, expiredAdvice: string): Table {
  const batch = (r: number, key: string) => `INDEX(${source().all(key)},MATCH(${r - 4},${source().all("rank")},0))`;
  const listed = (r: number, f: string) => `IF(${r - 4}>SUM(${source().all("soon")}),"",${f})`;
  const t: Table = new Table("Expiring", 100, [
    { key: "item", label: "Item", width: 34, kind: "calc", format: "@", f: (r) => listed(r, batch(r, "item")) },
    { key: "batch", label: "Batch no.", width: 14, kind: "calc", format: "@", f: (r) => listed(r, `${batch(r, "batch")}&""`) },
    { key: "expiry", label: "Expiry date", width: 14, kind: "calc", format: FORMAT.date, f: (r) => listed(r, batch(r, "expiry")) },
    { key: "days", label: "Days left", width: 11, kind: "calc", format: "0;[Red]-0;0", f: (r) => listed(r, `${t.at("expiry", r)}-${today}`) },
    { key: "left", label: "Still in stock", width: 12, kind: "calc", format: FORMAT.count, f: (r) => listed(r, batch(r, "remain")) },
    { key: "value", label: "Cost (KES)", width: 14, kind: "calc", f: (r) => listed(r, `ROUND(${batch(r, "remain")}*${batch(r, "each")},2)`) },
    { key: "do", label: "What to do", width: 44, kind: "calc", format: "@", warn: true, f: (r) => listed(r, `IF(${t.at("days", r)}<=0,"${expiredAdvice}",IF(${t.at("days", r)}<=30,"Use first, or ask for a swap",""))`) },
  ]);
  return t;
}

export async function drawExpiring(wb: Workbook, t: Table, source: Table, today: string, alertDays: string): Promise<void> {
  const ws = t.draw(wb, { title: "Expiring stock", hint: "Worked out as if the earliest expiry is always used first. Nothing to type here." });
  // Added up from the batches themselves: the list may be too short to show them all.
  const worth = (sign: string) => `TEXT(SUMPRODUCT((${source.all("soon")}=1)*(${source.all("expiry")}${sign}${today})*${source.all("remain")}*${source.all("each")}),"#,##0")`;
  say(ws, "B3", `"Expired: KES "&${worth("<=")}&".  Expiring in the next "&${alertDays}&" days: KES "&${worth(">")}&"."&IF(SUM(${source.all("soon")})>${t.rows},"  There are more than the ${t.rows} shown.","")`, { bold: true, color: COLOR.alert });
  await protect(ws);
}
