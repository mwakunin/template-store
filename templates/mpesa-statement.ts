// M-Pesa statement analyser: paste a statement, and each line is sorted into a
// category by rules the customer can change.
//
// Safaricom publishes no fixed layout, and phone, till and paybill statements
// differ. So columns are found by their headings, and wording lives in Rules.
import { fixCount, notIn, Report, say, Setup, Table, type Line, type ReportLine } from "./blocks";
import {
  addSheet, banner, BOX, COLOR, column, FORMAT, input, licenceSheet, newWorkbook, protect, startSheet,
  type ExcelCheck, type Template,
} from "./kit";

const UNSORTED = "Not sorted";
const WIDE = 14; // columns a pasted statement may have
const HEAD = 4;

const HEADINGS = [
  ["time", "Completion Time"], ["details", "Details"], ["in", "Paid In"], ["out", "Withdrawn"],
  ["balance", "Balance"], ["status", "Transaction Status"], ["receipt", "Receipt No."],
] as const;
type Heading = (typeof HEADINGS)[number][0];

const setup = new Setup(
  [
    { key: "name", label: "Business or your name", demo: "Baraka Office Supplies" },
    { key: "start", label: "First month to show", formula: () => `IF(COUNT(${sorted.all("date")})=0,DATE(2027,1,1),MIN(${sorted.all("date")})-DAY(MIN(${sorted.all("date")}))+1)`, format: FORMAT.month, kind: "date" },
    ...HEADINGS.map(([key, value]) => ({ key, label: `Heading over the ${{ time: "date and time", details: "details", in: "money in", out: "money out", balance: "balance", status: "status, if any", receipt: "receipt number" }[key]}`, value })),
  ],
  [
    { key: "in", label: "Money in", rows: 8, names: ["Customers paid", "Received from people", "Received from banks and businesses"] },
    { key: "out", label: "Money out", rows: 18, names: ["Paid to tills", "Paid to paybills", "Sent to people", "Electricity and water", "Airtime and data", "KRA and government", "M-Pesa charges", "Reversals and refunds"] },
    { key: "moved", label: "Moved, not spent", rows: 8, names: ["Cash withdrawn", "Cash deposited", "Moved to the bank", "Savings on M-Pesa", "Fuliza and M-Pesa loans"] },
  ],
  [],
  [
    "The headings must be the same as the ones at the top of your statement. Capital letters don't matter.",
    "Add or rename categories in the yellow cells, then use the new names on the Rules sheet.",
  ],
);

// First match wins, so narrow words come before wide ones.
const RULES: [words: string, category: string][] = [
  ["Funds Charge", "M-Pesa charges"], ["Pay Bill Charge", "M-Pesa charges"], ["Merchant Charge", "M-Pesa charges"], ["Withdrawal Charge", "M-Pesa charges"], ["Transaction Charge", "M-Pesa charges"], ["Tariff", "M-Pesa charges"],
  ["Reversal", "Reversals and refunds"],
  ["OverDraft", "Fuliza and M-Pesa loans"], ["Overdraw", "Fuliza and M-Pesa loans"], ["OD Loan", "Fuliza and M-Pesa loans"], ["M-Shwari Loan", "Fuliza and M-Pesa loans"], ["KCB M-PESA Loan", "Fuliza and M-Pesa loans"],
  ["M-Shwari", "Savings on M-Pesa"], ["KCB M-PESA", "Savings on M-Pesa"],
  ["Airtime", "Airtime and data"], ["Bundle", "Airtime and data"],
  ["KPLC", "Electricity and water"], ["Water and Sewerage", "Electricity and water"], ["City Water", "Electricity and water"],
  ["Kenya Revenue", "KRA and government"], ["eCitizen", "KRA and government"],
  ["Pay Bill from", "Customers paid"], ["Pay Bill Online from", "Customers paid"], ["Merchant Payment from", "Customers paid"], ["Merchant Payment Online from", "Customers paid"],
  ["Settlement", "Moved to the bank"], ["Transfer to Bank", "Moved to the bank"],
  ["Deposit of Funds", "Cash deposited"], ["Cash Deposit", "Cash deposited"],
  ["Withdrawal At Agent", "Cash withdrawn"], ["Agent Till", "Cash withdrawn"], ["Cash Withdrawal", "Cash withdrawn"],
  ["Salary Payment", "Received from banks and businesses"], ["Business Payment from", "Received from banks and businesses"], ["Promotion Payment", "Received from banks and businesses"],
  ["Funds received from", "Received from people"], ["Received from", "Received from people"],
  ["Small Business to", "Paid to tills"], ["Merchant Payment", "Paid to tills"], ["Buy Goods", "Paid to tills"],
  ["Pay Bill", "Paid to paybills"],
  ["Customer Transfer", "Sent to people"], ["Send Money", "Sent to people"],
];
const OWN_RULES = 40;

const rules: Table = new Table("Rules", OWN_RULES + 60, [
  { key: "words", label: "When the details contain", width: 38, kind: "text" },
  { key: "cat", label: "Put it under", width: 36, kind: "pick", list: setup.categories(), help: "Choose a category. You can add one on the Setup sheet." },
  { key: "found", label: "Lines it sorted", width: 12, kind: "calc", format: FORMAT.count, f: (r) => `IF(${rules.at("words", r)}="",0,COUNTIF(${sorted.all("rule")},${r - rules.first + 1}))` },
  {
    key: "fix", label: "Fix this", width: 28, kind: "calc", format: "@", warn: true,
    f: (r) => `IF(AND(${rules.at("words", r)}="",${rules.at("cat", r)}=""),"",IF(${rules.at("words", r)}="","Add the words to look for",IF(${rules.at("cat", r)}="","Pick a category",IF(${notIn(setup.categories(), rules.at("cat", r))},"Category not on Setup",""))))`,
  },
]);

const changes: Table = new Table("One-off changes", 200, [
  { key: "receipt", label: "Receipt no.", width: 20, kind: "code" },
  { key: "cat", label: "Put it under", width: 36, kind: "pick", list: setup.categories() },
  { key: "why", label: "Note to yourself", width: 40, kind: "text" },
  {
    key: "fix", label: "Fix this", width: 32, kind: "calc", format: "@", warn: true,
    f: (r) => `IF(AND(${changes.at("receipt", r)}="",${changes.at("cat", r)}=""),"",IF(${notIn(sorted.all("receipt"), changes.at("receipt", r))},"Receipt is not in the statement",IF(${notIn(setup.categories(), changes.at("cat", r))},"Pick a category from the list","")))`,
  },
]);

const colNo = (h: Heading) => `Statement!$${column(2 + HEADINGS.findIndex(([k]) => k === h))}$2`;
/** The pasted cell as text, or nothing when the statement has no such column. */
const pasted = (h: Heading, r: number) => `IF(${colNo(h)}=0,"",INDEX(Statement!$B${r}:$${column(1 + WIDE)}${r},1,MAX(1,${colNo(h)}))&"")`;

const sorted: Table = new Table("Sorted", 5_000, [
  {
    key: "date", label: "Date", width: 14, kind: "calc", format: FORMAT.date,
    // The time arrives as text (2026-10-01 or 01-10-2026) or already as an Excel date.
    f: (r) => {
      const t = sorted.at("time", r);
      const part = (from: number, n: number) => `VALUE(MID(${t},${from},${n}))`;
      return `IF(${t}="","",IFERROR(IF(OR(MID(${t},5,1)="-",MID(${t},5,1)="/"),DATE(${part(1, 4)},${part(6, 2)},${part(9, 2)}),IF(OR(MID(${t},3,1)="-",MID(${t},3,1)="/"),DATE(${part(7, 4)},${part(4, 2)},${part(1, 2)}),INT(VALUE(${t})))),""))`;
    },
  },
  { key: "details", label: "Details", width: 60, kind: "calc", format: "@", f: (r) => pasted("details", r) },
  { key: "in", label: "Money in", width: 14, kind: "calc", f: (r) => amount("rawIn", r) },
  { key: "out", label: "Money out", width: 14, kind: "calc", f: (r) => amount("rawOut", r) },
  {
    key: "cat", label: "Category", width: 34, kind: "calc", format: "@", bold: true,
    f: (r) => `IF(${sorted.at("time", r)}="","",IF(${sorted.at("ok", r)}=0,"Not completed",IFERROR(INDEX(${changes.all("cat")},MATCH(${sorted.at("receipt", r)},${changes.all("receipt")},0)),IF(${sorted.at("rule", r)}=0,"${UNSORTED}",INDEX(${rules.all("cat")},MAX(1,${sorted.at("rule", r)}))))))`,
  },
  { key: "receipt", label: "Receipt no.", width: 15, kind: "calc", format: "@", f: (r) => pasted("receipt", r) },
  {
    key: "fix", label: "Fix this", width: 28, kind: "calc", format: "@", warn: true,
    f: (r) => {
      const bad = (k: string) => `AND(${sorted.at(k, r)}<>"",ISERROR(VALUE(SUBSTITUTE(${sorted.at(k, r)},",",""))))`;
      return `IF(AND(${sorted.at("time", r)}="",${sorted.at("details", r)}=""),"",IF(${sorted.at("date", r)}="","Can't read the date",IF(OR(${bad("rawIn")},${bad("rawOut")}),"Can't read the amount",IF(AND(${sorted.at("ok", r)}=1,${sorted.at("in", r)}+${sorted.at("out", r)}=0),"No money in or out",""))))`;
    },
  },
  ...(["time", "rawIn", "rawOut", "bal"] as const).map((key) => ({
    key, label: "Working", width: 12, kind: "calc" as const, format: "@", hidden: true,
    f: (r: number) => pasted(({ time: "time", rawIn: "in", rawOut: "out", bal: "balance" } as const)[key], r),
  })),
  // Statements also list payments that failed.
  { key: "ok", label: "Working", width: 12, kind: "calc", format: FORMAT.count, hidden: true, f: (r) => `IF(${colNo("status")}=0,1,IF(OR(${pasted("status", r)}="",ISNUMBER(SEARCH("complete",${pasted("status", r)}))),1,0))` },
  // The first rule that fits. INDEX(…,0) makes Excel 2016 look at the whole list:
  // SUMPRODUCT(MAX(…)) looks only at the rule on the same row.
  { key: "rule", label: "Working", width: 12, kind: "calc", format: FORMAT.count, hidden: true, f: (r) => `IF(${sorted.at("details", r)}="",0,IFERROR(MATCH(1,INDEX((${rules.all("words")}<>"")*ISNUMBER(SEARCH(${rules.all("words")},${sorted.at("details", r)})),0),0),0))` },
]);
function amount(raw: string, r: number): string {
  return `IF(OR(${sorted.at("ok", r)}=0,${sorted.at(raw, r)}=""),0,IFERROR(ABS(VALUE(SUBSTITUTE(${sorted.at(raw, r)},",",""))),0))`;
}

const lookUp: Table = new Table("Look up", 60, [
  { key: "words", label: "Name, phone or till number", width: 34, kind: "text" },
  { key: "lines", label: "Lines", width: 10, kind: "calc", format: FORMAT.count, f: (r) => `IF(${lookUp.at("words", r)}="",0,COUNTIFS(${sorted.all("details")},"*"&${lookUp.at("words", r)}&"*",${sorted.all("ok")},1))` },
  ...([["in", "They sent you"], ["out", "You sent them"]] as const).map(([key, label]) => ({
    key, label, width: 16, kind: "calc" as const, f: (r: number) => `IF(${lookUp.at("words", r)}="",0,SUMIFS(${sorted.all(key)},${sorted.all("details")},"*"&${lookUp.at("words", r)}&"*"))`,
  })),
]);

const inMonth = (m: string) => `${sorted.all("date")},">="&${m}$5,${sorted.all("date")},"<"&EDATE(${m}$5,1)`;
const net = (cat: string, m: string, plus: "in" | "out") => {
  const part = (k: string) => `SUMIFS(${sorted.all(k)},${sorted.all("cat")},${cat},${inMonth(m)})`;
  return `${part(plus)}-${part(plus === "in" ? "out" : "in")}`;
};
const group = (key: string, plus: "in" | "out"): ReportLine[] => setup.groupRows(key).map((row, i) => {
  const c = `Setup!$F$${row}`;
  // Lines under "Not sorted" have a line of their own below, even if Setup has a category of that name.
  return { key: `${key}${i}`, label: "", labelRef: c, f: (m) => `IF(OR(${c}="",${c}="${UNSORTED}",${setup.categoryRepeats(row)}),0,${net(c, m, plus)})` };
});
const summary: Report = new Report("Summary", [
  { heading: "Money in" },
  ...group("in", "in"),
  { key: "in", label: "Total money in", strong: true, f: (m) => summary.sum("in0", "in7", m) },
  { heading: "Money out" },
  ...group("out", "out"),
  { key: "out", label: "Total money out", strong: true, f: (m) => summary.sum("out0", "out17", m) },
  { key: "left", label: "In less out", strong: true, f: (m) => `${summary.ref("in", m)}-${summary.ref("out", m)}` },
  { heading: "Moved, not spent (minus means it left M-Pesa)" },
  ...group("moved", "in"),
  { key: "unsorted", label: `${UNSORTED}: add a rule for these`, f: (m) => net(`"${UNSORTED}"`, m, "in") },
  { key: "change", label: "Change in your M-Pesa balance", strong: true, f: (m) => `${summary.ref("left", m)}+${summary.sum("moved0", "moved7", m)}+${summary.ref("unsorted", m)}` },
]);

// --- Demo: a made-up month and a half, written oldest first --------------------------------
type Move = [time: string, details: string, amount: number];
const OPENING = 12_400;
const moves: Move[] = [
  ["2027-01-02 09:12:40", "Funds received from - 0700***001 JANE EXAMPLE", 3_500],
  ["2027-01-03 10:05:11", "Merchant Payment to 000001 - RUIRU TIMBER YARD", -6_800],
  ["2027-01-03 10:05:11", "Pay Merchant Charge", -34],
  ["2027-01-05 08:30:02", "Pay Bill Online to 000002 - KPLC PREPAID Acc. 00000000001", -1_500],
  ["2027-01-05 08:30:02", "Pay Bill Charge", -10],
  ["2027-01-08 17:44:20", "Funds received from - 0700***002 KAMAU EXAMPLE", 18_000],
  ["2027-01-09 12:01:55", "Customer Transfer to - 0700***003 PETER EXAMPLE", -4_000],
  ["2027-01-09 12:01:55", "Customer Transfer of Funds Charge", -57],
  ["2027-01-12 07:20:31", "Airtime Purchase", -500],
  ["2027-01-15 16:10:09", "Customer Withdrawal At Agent Till 000004 - MAMA MBOGA SHOP", -5_000],
  ["2027-01-15 16:10:09", "Withdrawal Charge", -69],
  ["2027-01-21 11:33:47", "Business Payment from 000005 - EXAMPLE BANK via API", 25_000],
  ["2027-01-25 13:02:18", "Pay Bill Online to 000006 - THIKA RENTALS Acc. SHOP 4", -18_000],
  ["2027-01-25 13:02:18", "Pay Bill Charge", -87],
  ["2027-01-30 19:45:00", "M-Shwari Deposit", -2_000],
  ["2027-02-01 09:00:12", "Funds received from - 0700***001 JANE EXAMPLE", 4_200],
  ["2027-02-03 15:21:36", "Merchant Payment to 000001 - RUIRU TIMBER YARD", -9_300],
  ["2027-02-03 15:21:36", "Pay Merchant Charge", -46],
  ["2027-02-04 08:08:08", "Funds received from - 0700***007 ST MARYS EXAMPLE SCHOOL", 31_000],
  ["2027-02-06 10:10:10", "Kiosk stall fee 000008", -1_200],
  ["2027-02-10 18:18:18", "Customer Bundle Purchase", -1_000],
  ["2027-02-12 14:00:00", "Pay Bill Online to 000009 - KENYA REVENUE AUTHORITY Acc. 000", -3_400],
];
const demoCategory = (details: string) => RULES.find(([words]) => details.toLowerCase().includes(words.toLowerCase()))?.[1] ?? UNSORTED;
const CHANGED = 6; // KAMAU EXAMPLE is a customer, not a friend
const sumOf = (month: number, test: (m: Move, i: number) => boolean) =>
  moves.filter((m, i) => Number(m[0].slice(5, 7)) === month && test(m, i)).reduce((t, m) => t + m[2], 0);
const IN_NAMES = ["Customers paid", "Received from people", "Received from banks and businesses"];
const MOVED_NAMES = ["Cash withdrawn", "Cash deposited", "Moved to the bank", "Savings on M-Pesa", "Fuliza and M-Pesa loans", UNSORTED];
const receipt = (i: number) => `TA${String(moves.findIndex((m) => m[0] === moves[i][0])).padStart(2, "0")}EXAMPL`;

const st = (row: number, cells: (string | number)[]) =>
  cells.map((value, i) => ({ sheet: "Statement", cell: `${column(2 + i)}${row}`, value })).filter((c) => c.value !== "");

const checks: ExcelCheck[] = [
  {
    name: "a phone statement: amounts and dates as text, minus signs, failed payments and charges",
    set: [
      ...st(5, ["TX3", "2026-11-30 18:00:01", "Customer Transfer to - 0700***003 PETER EXAMPLE", "Completed", "", "-1,250.00", "8,723.00"]),
      ...st(6, ["TX3", "2026-11-30 18:00:01", "Customer Transfer of Funds Charge", "Completed", "", "-27.00", "9,973.00"]),
      ...st(7, ["TX2", "2026-11-02 08:15:00", "Customer Transfer to - 0700***004 OTHER", "Failed", "", "-900.00", "10,000.00"]),
      ...st(8, ["TX1", "2026-10-01 07:05:09", "Funds received from - 0700***001 JANE EXAMPLE", "Completed", "10,000.00", "", "10,000.00"]),
    ],
    expect: [
      { ...sorted.cell("in", 4), value: 10_000 }, { ...sorted.cell("out", 1), value: 1_250 }, { ...sorted.cell("out", 3), value: 0 },
      { ...sorted.cell("cat", 1), value: "Sent to people" }, { ...sorted.cell("cat", 2), value: "M-Pesa charges" }, { ...sorted.cell("cat", 3), value: "Not completed" }, { ...sorted.cell("cat", 4), value: "Received from people" },
      { ...sorted.cell("date", 1), value: 46_356 },
      // October is the first month, found from the statement.
      { ...summary.cell("in", 0), value: 10_000 }, { ...summary.cell("out", 1), value: 1_277 }, { ...summary.cell("change", 12), value: 8_723 },
      { sheet: "Summary", cell: "B3", value: "The balances agree with the lines." },
    ],
  },
  {
    name: "your own rule and a one-off change win over the ready-made rules",
    set: [
      ...rules.type(1, { words: "peter", cat: "Paid to tills" }),
      ...changes.type(1, { receipt: "TX1", cat: "Customers paid" }),
      ...lookUp.type(1, { words: "peter" }),
    ],
    expect: [
      { ...sorted.cell("cat", 1), value: "Paid to tills" }, { ...sorted.cell("cat", 4), value: "Customers paid" },
      { ...rules.cell("found", 1), value: 1 }, { ...lookUp.cell("lines", 1), value: 1 }, { ...lookUp.cell("out", 1), value: 1_250 },
    ],
  },
  {
    name: "a till statement with its columns in another order, and a line pasted twice",
    set: [
      ...st(HEAD, ["Receipt No.", "Completion Time", "Initiation Time", "Details", "Transaction Status", "Paid In", "Withdrawn", "Balance"]),
      // A zero clears what the first check left in a cell.
      ...st(5, ["TX9", "2026-12-05 10:00:00", "2026-12-05 09:59:58", "Merchant Payment from 0700***009 - MARY EXAMPLE", "Completed", 700, 0, 850]),
      ...st(6, ["TX8", "2026-12-04 10:00:00", "2026-12-04 09:59:58", "Something new", "Completed", 100, 0, 150]),
      ...[7, 8].flatMap((r) => st(r, ["TX7", "2026-12-03 10:00:00", "2026-12-03 09:59:58", "Something new", "Completed", 50, 0, 50])),
    ],
    expect: [
      { ...sorted.cell("cat", 1), value: "Customers paid" }, { ...sorted.cell("in", 1), value: 700 }, { ...sorted.cell("cat", 2), value: UNSORTED },
      { ...summary.cell("unsorted", 0), value: 200 },
      { sheet: "Summary", cell: "B3", value: "The balances don't agree with the lines. A line may be missing, or pasted twice." },
    ],
  },
  {
    name: "a category typed twice on Setup, or named like the unsorted line, is counted once",
    set: [
      { sheet: "Setup", cell: `F${setup.groupRows("in")[6]}`, value: "Customers paid" }, { sheet: "Setup", cell: `F${setup.groupRows("in")[7]}`, value: UNSORTED },
    ],
    expect: [
      { ...summary.cell("in0", 0), value: 700 }, { ...summary.cell("in6", 0), value: 0 }, { ...summary.cell("in7", 0), value: 0 },
      { ...summary.cell("unsorted", 0), value: 200 }, { ...summary.cell("change", 0), value: 900 },
    ],
  },
];

const demoChecks: ExcelCheck[] = [{
  name: "demo totals agree with a separate sum",
  set: [],
  expect: [
    ...[1, 2].flatMap((month) => {
      const isIn = (m: Move) => IN_NAMES.includes(demoCategory(m[1]));
      const isMoved = (m: Move) => MOVED_NAMES.includes(demoCategory(m[1]));
      return [
        { ...summary.cell("in", month - 1), value: sumOf(month, isIn) },
        { ...summary.cell("out", month - 1), value: -sumOf(month, (m) => !isIn(m) && !isMoved(m)) },
        { ...summary.cell("change", month - 1), value: sumOf(month, () => true) },
      ];
    }),
    { ...summary.cell("in0", 0), value: 18_000 },
    { ...summary.cell("unsorted", 1), value: -1_200 },
    { ...lookUp.cell("out", 1), value: 16_100 },
    { sheet: "Summary", cell: "B3", value: "The balances agree with the lines." },
    { sheet: "Summary", cell: "C3", value: "" },
  ],
}];

export const mpesaStatement: Template = {
  slug: "mpesa-statement",
  preview: ["Summary", "Sorted", "Look up"],
  checks,
  demoChecks,

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "M-Pesa statement analyser",
      what: "Paste your statement and see where the money came from and went, month by month.",
      steps: [
        "Get your statement as an Excel or CSV file. From a till or paybill, download it from the M-Pesa business portal.",
        "If yours is a PDF, turn it into a table first: in Excel 2021 or Microsoft 365, use Data > Get Data > From File > From PDF. If it asks for a password, open the PDF with its code, print it to a new PDF and use that one.",
        "Copy the whole table with its headings. On the Statement sheet click the first yellow heading, then right-click > Paste Special > Values.",
        "If your headings have other names, type them on the Setup sheet.",
        `Look at Sorted for lines marked "${UNSORTED}". On the Rules sheet, add a word from those lines and pick a category, such as a supplier's name.`,
        "Read the Summary. Use Look up to see everything paid to or by one person, phone or till.",
      ],
      sheets: [
        ["Setup", "Your categories, and the headings your statement uses."],
        ["Statement", `Paste your statement here. Room for ${sorted.rows.toLocaleString("en-KE")} lines.`],
        ["Summary", "Money in and out by category, for 12 months."],
        ["Sorted", "Every line with its category."],
        ["Rules", "The words that decide each category. Yours go at the top and win."],
        ["One-off changes", "To move a single payment, type its receipt number here."],
        ["Look up", "Totals for a name, phone or till number."],
      ],
      notes: [
        "Safaricom's wording differs between statements and changes over time. Look through Sorted once before you rely on the totals.",
        "Pasting a longer statement over the old one is safe: your rules and one-off changes stay.",
        "Cash you withdraw is shown as moved, not spent. Record what you spent it on in your cashbook.",
        "A statement has other people's names and numbers. Put a password on this file: File > Info > Protect Workbook > Encrypt with Password.",
      ],
      version,
      paid: true,
    });
    await setup.draw(wb, demo);

    // Row 2 holds the column numbers, found from the headings under it.
    const ws = addSheet(wb, "Statement", { widths: [3, 16, 22, 62, 20, 15, 15, 15, ...Array(WIDE - 7).fill(14)], landscape: true, freezeRow: HEAD });
    banner(ws, "Statement", "", 1 + WIDE);
    ws.getRow(2).hidden = true;
    HEADINGS.forEach(([key], i) => { ws.getCell(2, 2 + i).value = { formula: `IFERROR(MATCH(${setup.ref(key)},$B$${HEAD}:$${column(1 + WIDE)}$${HEAD},0),0)` } as never; });
    const missing = (["time", "details", "in", "out"] as const).map((h) => `IF(${colNo(h)}=0," "&${setup.ref(h)}&".","")`).join("&");
    say(ws, "B3", `IF(${missing}="","Click the yellow Receipt No. heading below and paste your whole statement, headings included (Paste Special > Values).","Heading not found:"&${missing}&" Type your statement's own headings on the Setup sheet.")`, { bold: true, color: COLOR.brand });
    ["Receipt No.", "Completion Time", "Details", "Transaction Status", "Paid In", "Withdrawn", "Balance"].forEach((h, i) => { input(ws, `${column(2 + i)}${HEAD}`, h); });
    for (let c = 1; c <= WIDE; c++) {
      const h = input(ws, `${column(1 + c)}${HEAD}`);
      h.font = { name: "Calibri", size: 11, bold: true, color: { argb: COLOR.ink } };
      h.border = { ...BOX, bottom: { style: "medium", color: { argb: COLOR.brand } } };
      for (let i = 0; i < sorted.rows; i++) input(ws, `${column(1 + c)}${sorted.first + i}`);
    }
    if (demo) {
      let balance = OPENING;
      const rows = moves.map((m, i) => { balance += m[2]; return [receipt(i), m[0], m[1], "Completed", m[2] > 0 ? m[2] : null, m[2] < 0 ? m[2] : null, balance]; });
      rows.reverse().forEach((row, i) => row.forEach((v, c) => { if (v !== null) ws.getCell(sorted.first + i, 2 + c).value = v; }));
    }
    await protect(ws);

    const sum = await summary.draw(wb, { title: "Summary", hint: "Worked out from your statement. Nothing to type here.", start: setup.ref("start"), labelWidth: 48 });
    fixCount(sum, "C3", [sorted, rules, changes]);
    // Whichever way the statement runs, first balance to last must equal what moved.
    const n = `MAX(1,SUMPRODUCT(--(LEN(${sorted.all("time")})>0)))`;
    const bal = (i: string) => `IFERROR(VALUE(SUBSTITUTE(INDEX(${sorted.all("bal")},${i}),",","")),0)`;
    const moved = (i: string) => `INDEX(${sorted.all("in")},${i})-INDEX(${sorted.all("out")},${i})`;
    const total = `SUM(${sorted.all("in")})-SUM(${sorted.all("out")})`;
    const gap = (first: string, last: string) => `ABS(${bal(last)}-(${bal(first)}-(${moved(first)}))-(${total}))<0.01`;
    say(sum, "B3", `IF(OR(${colNo("balance")}=0,SUM(${sorted.all("in")})+SUM(${sorted.all("out")})=0),"",IF(OR(${gap("1", n)},${gap(n, "1")}),"The balances agree with the lines.","The balances don't agree with the lines. A line may be missing, or pasted twice."))`, { bold: true, color: COLOR.brand });
    await protect(sum);

    await protect(sorted.draw(wb, { title: "Sorted", hint: "Each line of your statement with its category. To change one, add a rule or a one-off change.", freezeCol: 2 }));
    const ready: Line[] = [
      ...Array.from({ length: OWN_RULES }, () => ({})),
      ...RULES.map(([words, cat]) => ({ words, cat })),
    ];
    await protect(rules.draw(wb, { title: "Rules", hint: `The first rule that fits is used. Lines 1 to ${OWN_RULES} are yours; the ready-made ones follow.`, data: ready }));
    await protect(changes.draw(wb, { title: "One-off changes", hint: "For a single payment that belongs somewhere else. These win over every rule.", data: demo ? [{ receipt: receipt(CHANGED - 1), cat: "Customers paid", why: "Paid for two desks" }] : undefined }));
    await protect(lookUp.draw(wb, { title: "Look up", hint: "Type part of a name, phone or till number, as it appears in the details.", data: demo ? [{ words: "RUIRU TIMBER" }, { words: "0700***001" }, { words: "THIKA RENTALS" }] : undefined }));
    await licenceSheet(wb, true);
    return wb;
  },
};
