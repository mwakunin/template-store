// Daily cashbook: one line for each time money moves, with a running balance
// for cash, M-Pesa and bank, and a monthly summary.
import {
  addSheet, banner, calc, choose, COLOR, column, day, FORMAT, headers, input, licenceSheet, newWorkbook, onlyAmounts,
  onlyDates, protect, startSheet, text, warnWhenFilled, type Template,
} from "./kit";
import { tableRows } from "./blocks";

const FIRST = 5;
const ROWS = tableRows(1_000);
const LAST = FIRST + ROWS - 1;
const TRANSFER = "Moved between accounts";

const IN_CATS = ["Sales", "Customer paid a debt", "Loan received", "Owner put money in", "Other money in"];
const OUT_CATS = [
  "Stock bought", "Transport and fuel", "Rent", "Wages and salaries", "Electricity and water", "Airtime and internet",
  "Repairs", "Advertising", "Licences and permits", "M-Pesa and bank charges", "KRA taxes", "Loan repaid", "Owner took money out", "Other expenses",
];
const IN_ROWS = 10;
const OUT_ROWS = 20;
const IN_FIRST = 6;
const TRANSFER_ROW = IN_FIRST + IN_ROWS;
const OUT_FIRST = TRANSFER_ROW + 1;
const OUT_LAST = OUT_FIRST + OUT_ROWS - 1;

type Row = [d: Date, details: string, dir: "In" | "Out", cat: string, where: "Cash" | "M-Pesa" | "Bank", amount: number, ref?: string];
const OPENING = { Cash: 12_000, "M-Pesa": 8_450, Bank: 65_000 };
const demoRows: Row[] = [
  [day(2027, 1, 2), "Counter sales", "In", "Sales", "Cash", 14_300],
  [day(2027, 1, 2), "Till sales", "In", "Sales", "M-Pesa", 22_850],
  [day(2027, 1, 3), "Flour and sugar, 10 bales", "Out", "Stock bought", "M-Pesa", 18_600, "TA31EXAMPL"],
  [day(2027, 1, 4), "Matatu to the market", "Out", "Transport and fuel", "Cash", 600],
  [day(2027, 1, 5), "January rent", "Out", "Rent", "Bank", 25_000],
  [day(2027, 1, 6), "Counter sales", "In", "Sales", "Cash", 11_900],
  [day(2027, 1, 7), "Mama Njeri paid her balance", "In", "Customer paid a debt", "M-Pesa", 3_200, "TA72EXAMPL"],
  [day(2027, 1, 8), "Cash taken to the bank", "Out", TRANSFER, "Cash", 20_000],
  [day(2027, 1, 8), "Cash taken to the bank", "In", TRANSFER, "Bank", 20_000],
  [day(2027, 1, 31), "Shop assistant, January", "Out", "Wages and salaries", "M-Pesa", 15_000],
  [day(2027, 2, 1), "Till sales", "In", "Sales", "M-Pesa", 27_400],
  [day(2027, 2, 2), "KPLC tokens", "Out", "Electricity and water", "M-Pesa", 2_000],
  [day(2027, 2, 5), "February rent", "Out", "Rent", "Bank", 25_000],
];

const S = "Cashbook";
const signed = (where?: string, from = 0, to = 12) =>
  demoRows
    .filter((r) => (!where || r[4] === where) && r[0].getUTCMonth() >= from && r[0].getUTCMonth() < to)
    .reduce((t, r) => t + (r[2] === "In" ? r[5] : -r[5]), 0);
const demoLast = FIRST + demoRows.length - 1;

const SUM_IN = 6; // first money-in row on the summary
const SUM_IN_TOTAL = SUM_IN + IN_ROWS;
const SUM_OUT = SUM_IN_TOTAL + 2;
const SUM_OUT_TOTAL = SUM_OUT + OUT_ROWS;
const SUM_LEFT = SUM_OUT_TOTAL + 1;
const SUM_BAL = SUM_LEFT + 3;

export const cashbook: Template = {
  slug: "daily-cashbook",
  preview: [S, "Summary", "Setup"],
  checks: [
    {
      name: "balances move, and a half-filled line is flagged",
      set: [
        { sheet: "Setup", cell: "C8", value: 1_000 },
        { sheet: S, cell: "B5", value: "2027-01-05" }, { sheet: S, cell: "D5", value: "In" }, { sheet: S, cell: "E5", value: "Sales" },
        { sheet: S, cell: "F5", value: "Cash" }, { sheet: S, cell: "G5", value: 500 },
        { sheet: S, cell: "B6", value: "2027-01-06" }, { sheet: S, cell: "D6", value: "Out" },
        { sheet: S, cell: "F6", value: "Cash" }, { sheet: S, cell: "G6", value: 200 },
        // The last line of the book must work like the first.
        { sheet: S, cell: `B${LAST}`, value: "2027-12-31" }, { sheet: S, cell: `D${LAST}`, value: "In" }, { sheet: S, cell: `E${LAST}`, value: "Sales" },
        { sheet: S, cell: `F${LAST}`, value: "Bank" }, { sheet: S, cell: `G${LAST}`, value: 75 },
      ],
      expect: [
        { sheet: S, cell: "I5", value: 1_500 },
        { sheet: S, cell: "I6", value: 1_300 },
        { sheet: S, cell: "L5", value: "" },
        { sheet: S, cell: "L6", value: "Pick a category" },
        { sheet: S, cell: `K${LAST}`, value: 75 },
        { sheet: "Summary", cell: "N6", value: 75 },
        { sheet: "Summary", cell: "C3", value: "1 line in the Cashbook needs fixing. Look for red text in its last column." },
      ],
    },
  ],
  demoChecks: [
    {
      name: "demo balances and summary agree with a separate sum",
      set: [],
      expect: [
        { sheet: S, cell: `I${demoLast}`, value: OPENING.Cash + signed("Cash") },
        { sheet: S, cell: `J${demoLast}`, value: OPENING["M-Pesa"] + signed("M-Pesa") },
        { sheet: S, cell: `K${demoLast}`, value: OPENING.Bank + signed("Bank") },
        { sheet: "Summary", cell: `C${SUM_LEFT}`, value: signed(undefined, 0, 1) },
        { sheet: "Summary", cell: `D${SUM_LEFT}`, value: signed(undefined, 1, 2) },
        { sheet: "Summary", cell: `O${SUM_LEFT}`, value: signed() },
        { sheet: "Summary", cell: `N${SUM_BAL + 3}`, value: OPENING.Cash + OPENING["M-Pesa"] + OPENING.Bank + signed() },
        { sheet: "Summary", cell: "C3", value: "" },
      ],
    },
  ],

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "Daily cashbook",
      what: "Know what you have in cash, M-Pesa and the bank, every day.",
      steps: [
        "On the Setup sheet, type the first month of your year and what you have today in cash, M-Pesa and the bank.",
        "Change the categories if you need to, before you start.",
        "On the Cashbook sheet, add one line each time money comes in or goes out.",
        "At the end of the day, count your cash and compare it with the cash balance.",
      ],
      sheets: [
        ["Setup", "Your business name, starting balances and categories."],
        [S, `One line for each payment in or out. Room for ${ROWS.toLocaleString("en-KE")} lines.`],
        ["Summary", "Money in and out for each month, by category."],
      ],
      notes: [
        `Moving money, such as taking cash to the bank, needs two lines: Out of one and In to the other. Use the category "${TRANSFER}" for both so it isn't counted as a sale or an expense.`,
        "If you rename a category after using it, change it on the old lines too.",
        "Add lines in date order so that the running balances make sense.",
      ],
      version,
      paid: false,
    });

    const setup = addSheet(wb, "Setup", { widths: [3, 34, 22, 5, 18, 34, 3] });
    banner(setup, "Setup", "Fill this in once, before you start.", 7);
    const field = (r: number, label: string, value: string | number | Date | null, format?: string) => {
      text(setup, `B${r}`, label, { bold: true });
      input(setup, `C${r}`, value, format).alignment = { horizontal: "right" };
    };
    field(4, "Business name", demo ? "Baraka General Shop" : null);
    field(5, "First month of your year", day(2027, 1, 1), FORMAT.month);
    text(setup, "B7", "What you have when you start", { bold: true, size: 13, color: COLOR.brand });
    field(8, "Cash", demo ? OPENING.Cash : null, FORMAT.money);
    field(9, "M-Pesa", demo ? OPENING["M-Pesa"] : null, FORMAT.money);
    field(10, "Bank", demo ? OPENING.Bank : null, FORMAT.money);
    onlyDates(setup, "C5");
    text(setup, "B12", "Type the first month as its first day, like 1/1/2027.", { color: COLOR.muted });

    headers(setup, 5, 5, ["Kind", "Category"]);
    const cat = (r: number, kind: string, name: string | undefined) => {
      text(setup, `E${r}`, kind, { color: COLOR.muted });
      input(setup, `F${r}`, name ?? null);
    };
    for (let i = 0; i < IN_ROWS; i++) cat(IN_FIRST + i, "Money in", IN_CATS[i]);
    cat(TRANSFER_ROW, "Neither", TRANSFER);
    setup.getCell(`F${TRANSFER_ROW}`).protection = { locked: true };
    setup.getCell(`F${TRANSFER_ROW}`).fill = { type: "pattern", pattern: "none" };
    for (let i = 0; i < OUT_ROWS; i++) cat(OUT_FIRST + i, "Money out", OUT_CATS[i]);
    await protect(setup);

    const ws = addSheet(wb, S, { widths: [3, 14, 36, 11, 27, 11, 15, 16, 15, 15, 15, 24], landscape: true, freezeRow: 4 });
    banner(ws, "Cashbook", "One line each time money comes in or goes out. Type in the yellow cells.", 12);
    headers(ws, 4, 2, ["Date", "Details", "In or Out", "Category", "Where", "Amount (KES)", "M-Pesa code or ref", "Cash balance", "M-Pesa balance", "Bank balance", "Fix this"]);
    const bal: [string, string, string][] = [["I", "Cash", "Setup!$C$8"], ["J", "M-Pesa", "Setup!$C$9"], ["K", "Bank", "Setup!$C$10"]];
    for (let i = 0; i < ROWS; i++) {
      const r = FIRST + i;
      const d = demo ? demoRows[i] : undefined;
      input(ws, `B${r}`, d?.[0] ?? null, FORMAT.date);
      input(ws, `C${r}`, d?.[1] ?? null);
      input(ws, `D${r}`, d?.[2] ?? null);
      input(ws, `E${r}`, d?.[3] ?? null);
      input(ws, `F${r}`, d?.[4] ?? null);
      input(ws, `G${r}`, d?.[5] ?? null, FORMAT.money);
      input(ws, `H${r}`, d?.[6] ?? null, "@");
      for (const [col, where, open] of bal) {
        calc(ws, `${col}${r}`,
          `IF($G${r}="","",${open}+SUMIFS($G$${FIRST}:$G${r},$D$${FIRST}:$D${r},"In",$F$${FIRST}:$F${r},"${where}")-SUMIFS($G$${FIRST}:$G${r},$D$${FIRST}:$D${r},"Out",$F$${FIRST}:$F${r},"${where}"))`);
      }
      calc(ws, `L${r}`,
        `IF(AND(B${r}="",C${r}="",D${r}="",E${r}="",F${r}="",G${r}=""),"",IF(B${r}="","Add the date",IF(OR(B${r}<Setup!$C$5,B${r}>=EDATE(Setup!$C$5,12)),"Date is outside your year",IF(D${r}="","Pick In or Out",IF(E${r}="","Pick a category",IF(COUNTIF(Setup!$F$${IN_FIRST}:$F$${OUT_LAST},E${r})=0,"Category not on Setup",IF(F${r}="","Pick where",IF(G${r}="","Add the amount",""))))))))`,
        "@");
    }
    onlyDates(ws, `B${FIRST}:B${LAST}`);
    choose(ws, `D${FIRST}:D${LAST}`, '"In,Out"');
    choose(ws, `E${FIRST}:E${LAST}`, `Setup!$F$${IN_FIRST}:$F$${OUT_LAST}`, "Choose a category from the list. You can change the list on the Setup sheet.");
    choose(ws, `F${FIRST}:F${LAST}`, '"Cash,M-Pesa,Bank"');
    onlyAmounts(ws, `G${FIRST}:G${LAST}`);
    warnWhenFilled(ws, `L${FIRST}:L${LAST}`, `L${FIRST}`);
    ws.pageSetup.printTitlesRow = "4:4";
    ws.autoFilter = `B4:L${LAST}`;
    await protect(ws);

    const sum = addSheet(wb, "Summary", { widths: [3, 30, ...Array(12).fill(13), 15], landscape: true, freezeRow: 5, freezeCol: 2 });
    banner(sum, "Monthly summary", "Worked out from the Cashbook. Nothing to type here.", 15);
    const flags = `SUMPRODUCT(--(LEN(${S}!$L$${FIRST}:$L$${LAST})>0))`;
    calc(sum, "C3", `IF(${flags}=0,"",${flags}&IF(${flags}=1," line in the Cashbook needs fixing."," lines in the Cashbook need fixing.")&" Look for red text in its last column.")`, "@", { bold: true, color: COLOR.alert }).border = {};
    headers(sum, 5, 2, ["", ...Array(12).fill(""), "Year"]);
    for (let m = 0; m < 12; m++) {
      const c = sum.getCell(5, 3 + m);
      c.value = { formula: `EDATE(Setup!$C$5,${m})` } as never;
      c.numFmt = FORMAT.month;
    }
    const net = (catRef: string, col: string, plus: "In" | "Out") => {
      const part = (dir: string) =>
        `SUMIFS(${S}!$G$${FIRST}:$G$${LAST},${S}!$E$${FIRST}:$E$${LAST},${catRef},${S}!$D$${FIRST}:$D$${LAST},"${dir}",${S}!$B$${FIRST}:$B$${LAST},">="&${col}$5,${S}!$B$${FIRST}:$B$${LAST},"<"&EDATE(${col}$5,1))`;
      return `IF(${catRef}="",0,${part(plus)}-${part(plus === "In" ? "Out" : "In")})`;
    };
    const block = (first: number, count: number, setupFirst: number, dir: "In" | "Out", totalLabel: string) => {
      for (let i = 0; i < count; i++) {
        const r = first + i;
        calc(sum, `B${r}`, `Setup!$F$${setupFirst + i}&""`, "@");
        for (let m = 0; m < 12; m++) calc(sum, `${column(3 + m)}${r}`, net(`Setup!$F$${setupFirst + i}`, column(3 + m), dir), FORMAT.whole);
        calc(sum, `O${r}`, `SUM(C${r}:N${r})`, FORMAT.whole, { bold: true });
      }
      const t = first + count;
      text(sum, `B${t}`, totalLabel, { bold: true });
      for (let c = 3; c <= 15; c++) calc(sum, `${column(c)}${t}`, `SUM(${column(c)}${first}:${column(c)}${t - 1})`, FORMAT.whole, { bold: true, soft: true });
    };
    block(SUM_IN, IN_ROWS, IN_FIRST, "In", "Total money in");
    text(sum, `B${SUM_OUT - 1}`, "Money out", { bold: true, color: COLOR.brand });
    block(SUM_OUT, OUT_ROWS, OUT_FIRST, "Out", "Total money out");
    text(sum, `B${SUM_LEFT}`, "In less out", { bold: true });
    for (let c = 3; c <= 15; c++) calc(sum, `${column(c)}${SUM_LEFT}`, `${column(c)}${SUM_IN_TOTAL}-${column(c)}${SUM_OUT_TOTAL}`, FORMAT.whole, { bold: true });

    text(sum, `B${SUM_BAL - 1}`, "Balance at the end of the month", { bold: true, color: COLOR.brand });
    bal.forEach(([, where, open], i) => {
      const r = SUM_BAL + i;
      text(sum, `B${r}`, where);
      for (let m = 0; m < 12; m++) {
        const col = column(3 + m);
        const part = (dir: string) => `SUMIFS(${S}!$G$${FIRST}:$G$${LAST},${S}!$F$${FIRST}:$F$${LAST},"${where}",${S}!$D$${FIRST}:$D$${LAST},"${dir}",${S}!$B$${FIRST}:$B$${LAST},"<"&EDATE(${col}$5,1))`;
        calc(sum, `${col}${r}`, `${open}+${part("In")}-${part("Out")}`, FORMAT.whole);
      }
    });
    text(sum, `B${SUM_BAL + 3}`, "Total", { bold: true });
    for (let m = 0; m < 12; m++) {
      const col = column(3 + m);
      calc(sum, `${col}${SUM_BAL + 3}`, `SUM(${col}${SUM_BAL}:${col}${SUM_BAL + 2})`, FORMAT.whole, { bold: true, soft: true });
    }
    // Transfers must cancel out; if one side is missing, the balances drift.
    calc(sum, `B${SUM_BAL + 5}`,
      `IF(ABS(N${SUM_BAL + 3}-SUM(Setup!$C$8:$C$10)-O${SUM_LEFT})<0.005,"","The balances don't match the money in and out. Check that every move between accounts has two lines, and that no line needs fixing.")`,
      "@", { bold: true, color: COLOR.alert }).border = {};
    await protect(sum);

    await licenceSheet(wb, false);
    return wb;
  },
};
