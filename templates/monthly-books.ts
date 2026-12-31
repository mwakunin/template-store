// Bookkeeping and monthly profit and loss: sales, expenses, who owes whom, and
// the expenses that have no eTIMS invoice.
import {
  addSheet, banner, calc, choose, COLOR, column, day, FORMAT, headers, input, licenceSheet, newWorkbook, onlyAmounts,
  onlyDates, onlyOnce, protect, startSheet, text, warnWhenFilled, type Sheet, type Template,
} from "./kit";
import { repeats, tableRows } from "./blocks";
import { VAT_RATE } from "./rates";

const FIRST = 5;
const ROWS = tableRows(1_500);
const LAST = FIRST + ROWS - 1;
const UNPAID = "Not paid yet";

const GROUPS = {
  sales: { label: "Sales", first: 6, rows: 8, names: ["Shop sales", "Services", "Delivery charged to customers", "Other sales"] },
  otherIn: { label: "Not sales", first: 14, rows: 4, names: ["Owner put money in", "Loan received", "Refund from a supplier"] },
  direct: { label: "Cost of sales", first: 18, rows: 6, names: ["Stock for resale", "Materials", "Casual labour on jobs", "Packaging"] },
  running: {
    label: "Running cost", first: 24, rows: 18,
    names: [
      "Rent", "Salaries and wages", "NSSF and Housing Levy, employer", "Electricity and water", "Transport and fuel", "Airtime and internet",
      "Repairs", "Advertising", "Licences and permits", "Insurance", "Professional fees", "M-Pesa and bank charges", "Loan interest", "Office costs", "Other running costs",
    ],
  },
  otherOut: { label: "Not a cost", first: 42, rows: 6, names: ["Owner took money out", "Loan repaid (not interest)", "Equipment bought", "KRA taxes paid (VAT, PAYE, income tax)"] },
} as const;
type Group = keyof typeof GROUPS;
const LISTS = { sales: { first: 6, last: 17 }, expenses: { first: 18, last: 47 } };
const SALES_LIST = `Setup!$F$${LISTS.sales.first}:$F$${LISTS.sales.last}`;
const EXPENSE_LIST = `Setup!$F$${LISTS.expenses.first}:$F$${LISTS.expenses.last}`;
/** The expense categories that count as a cost, so not drawings, loans or tax. */
const COST_LIST = `Setup!$F$18:$F$41`;

type Sale = [Date, string, string, string, number, "Yes" | "No", string];
type Expense = [Date, string, string, string, string | null, number, "Yes" | "No", string];
const demoSales: Sale[] = [
  [day(2027, 1, 4), "Walk-in customers", "Counter sales", "Shop sales", 69_600, "Yes", "M-Pesa"],
  [day(2027, 1, 9), "Kamau & Sons Hardware", "Desks and chairs", "Shop sales", 73_080, "Yes", "Bank"],
  [day(2027, 1, 15), "Thika Dental Clinic", "Assembly on site", "Services", 11_600, "Yes", UNPAID],
  [day(2027, 1, 20), "Owner", "Top-up for stock", "Owner put money in", 50_000, "No", "Bank"],
  [day(2027, 2, 3), "Walk-in customers", "Counter sales", "Shop sales", 92_800, "Yes", "M-Pesa"],
  [day(2027, 2, 11), "St Mary's School", "Classroom desks", "Shop sales", 116_000, "Yes", UNPAID],
];
const demoExpenses: Expense[] = [
  [day(2027, 1, 5), "Ruiru Timber Yard", "Chairs, 10", "Stock for resale", "0040012345", 58_000, "Yes", "Bank"],
  [day(2027, 1, 5), "Landlord", "January rent", "Rent", "0040020011", 25_000, "No", "Bank"],
  [day(2027, 1, 12), "Boda rider", "Deliveries", "Transport and fuel", null, 3_400, "No", "Cash"],
  [day(2027, 1, 31), "Staff", "January wages", "Salaries and wages", null, 32_000, "No", "M-Pesa"],
  [day(2027, 2, 2), "Ruiru Timber Yard", "Desks, 12", "Stock for resale", "0040012399", 87_000, "Yes", UNPAID],
  [day(2027, 2, 5), "Landlord", "February rent", "Rent", "0040020042", 25_000, "No", "Bank"],
  [day(2027, 2, 18), "Mabati Welders", "Shelf repair", "Repairs", null, 4_500, "No", "Cash"],
  [day(2027, 2, 20), "Owner", "Family", "Owner took money out", null, 20_000, "No", "M-Pesa"],
];

// Totals worked out apart from the sheet's formulas. The demo shop is
// registered for VAT at 16%, so its amounts are split before they are compared.
const inGroup = (g: Group, c: string) => (GROUPS[g].names as readonly string[]).includes(c);
const exVat = (amount: number, vat: string) => (vat === "Yes" ? amount - Math.round((amount * 16 * 100) / 116) / 100 : amount);
const saleTotal = (m: number) => demoSales.filter((s) => s[0].getUTCMonth() === m && inGroup("sales", s[3])).reduce((t, s) => t + exVat(s[4], s[5]), 0);
const costTotal = (g: Group, m: number) => demoExpenses.filter((e) => e[0].getUTCMonth() === m && inGroup(g, e[3])).reduce((t, e) => t + exVat(e[5], e[6]), 0);
const profit = (m: number) => saleTotal(m) - costTotal("direct", m) - costTotal("running", m);

const PL = { sales: 6, salesTotal: 14, direct: 16, directTotal: 22, gross: 23, running: 25, runningTotal: 43, net: 44, margin: 45 };

export const monthlyBooks: Template = {
  slug: "monthly-books",
  preview: ["Profit and loss", "Sales", "Expenses", "Owed and tax"],
  checks: [
    {
      name: "VAT comes out only when registered, and the last line works",
      set: [
        { sheet: "Setup", cell: "C6", value: "Yes" },
        { sheet: "Sales", cell: `B${LAST}`, value: "2027-12-31" }, { sheet: "Sales", cell: `E${LAST}`, value: "Services" },
        { sheet: "Sales", cell: `F${LAST}`, value: 1_160 }, { sheet: "Sales", cell: `G${LAST}`, value: "Yes" }, { sheet: "Sales", cell: `I${LAST}`, value: UNPAID },
        { sheet: "Expenses", cell: "B5", value: "2027-12-01" }, { sheet: "Expenses", cell: "E5", value: "Rent" }, { sheet: "Expenses", cell: "G5", value: 400 },
        { sheet: "Expenses", cell: "J5", value: "Cash" },
      ],
      expect: [
        { sheet: "Sales", cell: `H${LAST}`, value: 160 },
        { sheet: "Profit and loss", cell: `N${PL.salesTotal}`, value: 1_000 },
        { sheet: "Profit and loss", cell: `N${PL.net}`, value: 600 },
        { sheet: "Owed and tax", cell: "O6", value: 1_160 },
        { sheet: "Owed and tax", cell: "O11", value: 400 },
      ],
    },
    {
      name: "not registered: nothing is taken out for VAT",
      set: [{ sheet: "Setup", cell: "C6", value: "No" }],
      expect: [
        { sheet: "Sales", cell: `H${LAST}`, value: 0 },
        { sheet: "Profit and loss", cell: `O${PL.salesTotal}`, value: 1_160 },
      ],
    },
    {
      name: "a category typed twice on Setup is counted once",
      set: [
        { sheet: "Setup", cell: "F10", value: "Shop sales" }, { sheet: "Setup", cell: "F22", value: "Rent" }, { sheet: "Setup", cell: "F41", value: "Rent" },
        { sheet: "Sales", cell: "B5", value: "2027-01-10" }, { sheet: "Sales", cell: "E5", value: "Shop sales" }, { sheet: "Sales", cell: "F5", value: 1_000 }, { sheet: "Sales", cell: "I5", value: "Cash" },
        { sheet: "Expenses", cell: "B6", value: "2027-01-11" }, { sheet: "Expenses", cell: "E6", value: "Rent" }, { sheet: "Expenses", cell: "G6", value: 300 }, { sheet: "Expenses", cell: "J6", value: "Cash" },
      ],
      expect: [
        { sheet: "Profit and loss", cell: `C${PL.salesTotal}`, value: 1_000 }, { sheet: "Profit and loss", cell: `C${PL.net}`, value: 700 },
      ],
    },
  ],
  demoChecks: [
    {
      name: "demo profit, debts and VAT agree with a separate sum",
      set: [],
      expect: [
        { sheet: "Profit and loss", cell: `C${PL.salesTotal}`, value: saleTotal(0) },
        { sheet: "Profit and loss", cell: `D${PL.salesTotal}`, value: saleTotal(1) },
        { sheet: "Profit and loss", cell: `C${PL.gross}`, value: saleTotal(0) - costTotal("direct", 0) },
        { sheet: "Profit and loss", cell: `C${PL.net}`, value: profit(0) },
        { sheet: "Profit and loss", cell: `D${PL.net}`, value: profit(1) },
        { sheet: "Profit and loss", cell: `O${PL.net}`, value: profit(0) + profit(1) },
        // Typed in by hand from the demo lines.
        { sheet: "Owed and tax", cell: "O6", value: 127_600 },
        { sheet: "Owed and tax", cell: "O7", value: 87_000 },
        { sheet: "Owed and tax", cell: "O11", value: 39_900 },
        { sheet: "Owed and tax", cell: "O15", value: 50_080 },
        { sheet: "Owed and tax", cell: "O16", value: 20_000 },
        { sheet: "Owed and tax", cell: "O17", value: 30_080 },
        { sheet: "Profit and loss", cell: "C3", value: "" },
      ],
    },
  ],

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "Bookkeeping and monthly profit and loss",
      what: "Type your sales and expenses. See your profit each month, who owes you, and the invoices you are missing.",
      steps: [
        "On the Setup sheet, type the first month of your year and say whether you are registered for VAT.",
        "Look through the categories and rename any you want, before you start.",
        "Add each sale on the Sales sheet and each cost on the Expenses sheet, on the day it happens, even if it isn't paid yet.",
        `When an unpaid sale or bill is paid, change "${UNPAID}" to how it was paid.`,
        "Open Profit and loss at the end of the month. Then use Owed and tax to chase debts and missing eTIMS invoices.",
      ],
      sheets: [
        ["Setup", "Your business, VAT and categories."],
        ["Sales", `Everything you sell, and other money coming in. Room for ${ROWS.toLocaleString("en-KE")} lines.`],
        ["Expenses", `Everything you buy or pay for. Room for ${ROWS.toLocaleString("en-KE")} lines.`],
        ["Profit and loss", "Sales, costs and profit for each month and the year."],
        ["Owed and tax", "Unpaid sales and bills, costs with no eTIMS invoice, and a VAT estimate."],
      ],
      notes: [
        "Profit counts a sale on the day you make it, not the day you are paid.",
        "Loans, money you put in or take out, equipment and tax payments are kept out of profit. Your accountant treats equipment separately.",
        "KRA can refuse a cost that has no eTIMS invoice. Some costs, such as wages, don't need one, so read that list with your accountant.",
        "The VAT figures are an estimate to help you plan. They are not your VAT return.",
      ],
      version,
      paid: true,
    });

    const setup = addSheet(wb, "Setup", { widths: [3, 34, 24, 5, 16, 40, 3] });
    banner(setup, "Setup", "Fill this in once, before you start.", 7);
    const field = (r: number, label: string, value: string | number | Date | null, format?: string) => {
      text(setup, `B${r}`, label, { bold: true });
      input(setup, `C${r}`, value, format).alignment = { horizontal: "right" };
    };
    field(4, "Business name", demo ? "Baraka Office Supplies" : null);
    field(5, "First month of your year", day(2027, 1, 1), FORMAT.month);
    field(6, "Registered for VAT?", demo ? "Yes" : "No");
    field(7, "VAT rate", VAT_RATE, "0%");
    choose(setup, "C6", '"Yes,No"');
    onlyDates(setup, "C5");
    text(setup, "B9", "Type the first month as its first day, like 1/1/2027.", { color: COLOR.muted });
    text(setup, "B10", "Blank categories are spare. Fill them in if you need more.", { color: COLOR.muted });
    headers(setup, 5, 5, ["Kind", "Category"]);
    for (const g of Object.values(GROUPS)) {
      for (let i = 0; i < g.rows; i++) {
        text(setup, `E${g.first + i}`, g.label, { color: COLOR.muted });
        input(setup, `F${g.first + i}`, g.names[i] ?? null);
      }
    }
    for (const l of Object.values(LISTS)) onlyOnce(setup, "F", l.first, l.last);
    await protect(setup);

    const vat = (amount: string, flag: string) => `IF(AND(Setup!$C$6="Yes",${flag}="Yes"),ROUND(${amount}*Setup!$C$7/(1+Setup!$C$7),2),0)`;
    const lineCheck = (r: number, cols: { cat: string; amount: string; paid: string }, list: string) =>
      `IF(AND(B${r}="",C${r}="",D${r}="",${cols.cat}${r}="",${cols.amount}${r}=""),"",IF(B${r}="","Add the date",IF(OR(B${r}<Setup!$C$5,B${r}>=EDATE(Setup!$C$5,12)),"Date is outside your year",IF(${cols.cat}${r}="","Pick a category",IF(COUNTIF(${list},${cols.cat}${r})=0,"Category not on Setup",IF(${cols.amount}${r}="","Add the amount",IF(${cols.paid}${r}="","Pick how it was paid","")))))))`;
    const PAID = `"Cash,M-Pesa,Bank,Card,Cheque,${UNPAID}"`;

    const sales = addSheet(wb, "Sales", { widths: [3, 14, 28, 34, 30, 16, 12, 14, 16, 18, 24], landscape: true, freezeRow: 4 });
    banner(sales, "Sales and money in", "One line for each sale, or one line a day for counter sales.", 11);
    headers(sales, 4, 2, ["Date", "Customer", "What for", "Category", "Amount, with VAT (KES)", "Has VAT?", "VAT in it", "Paid by", "Invoice or M-Pesa code", "Fix this"]);
    const exp = addSheet(wb, "Expenses", { widths: [3, 14, 28, 34, 30, 20, 16, 12, 14, 16, 24, 18], landscape: true, freezeRow: 4 });
    banner(exp, "Expenses", "One line for each cost. Write the eTIMS invoice number whenever you get one.", 12);
    headers(exp, 4, 2, ["Date", "Supplier", "What for", "Category", "eTIMS invoice no.", "Amount, with VAT (KES)", "Has VAT?", "VAT in it", "Paid by", "Fix this", "Cost with no eTIMS invoice"]);

    for (let i = 0; i < ROWS; i++) {
      const r = FIRST + i;
      const s = demo ? demoSales[i] : undefined;
      input(sales, `B${r}`, s?.[0] ?? null, FORMAT.date);
      input(sales, `C${r}`, s?.[1] ?? null);
      input(sales, `D${r}`, s?.[2] ?? null);
      input(sales, `E${r}`, s?.[3] ?? null);
      input(sales, `F${r}`, s?.[4] ?? null, FORMAT.money);
      input(sales, `G${r}`, s?.[5] ?? null).alignment = { horizontal: "center" };
      calc(sales, `H${r}`, vat(`F${r}`, `G${r}`));
      input(sales, `I${r}`, s?.[6] ?? null);
      input(sales, `J${r}`, null, "@");
      calc(sales, `K${r}`, lineCheck(r, { cat: "E", amount: "F", paid: "I" }, SALES_LIST), "@");

      const e = demo ? demoExpenses[i] : undefined;
      input(exp, `B${r}`, e?.[0] ?? null, FORMAT.date);
      input(exp, `C${r}`, e?.[1] ?? null);
      input(exp, `D${r}`, e?.[2] ?? null);
      input(exp, `E${r}`, e?.[3] ?? null);
      input(exp, `F${r}`, e?.[4] ?? null, "@");
      input(exp, `G${r}`, e?.[5] ?? null, FORMAT.money);
      input(exp, `H${r}`, e?.[6] ?? null).alignment = { horizontal: "center" };
      calc(exp, `I${r}`, vat(`G${r}`, `H${r}`));
      input(exp, `J${r}`, e?.[7] ?? null);
      calc(exp, `K${r}`, lineCheck(r, { cat: "E", amount: "G", paid: "J" }, EXPENSE_LIST), "@");
      calc(exp, `L${r}`, `IF(AND(E${r}<>"",G${r}<>"",F${r}=""),IF(COUNTIF(${COST_LIST},E${r})>0,G${r},0),0)`);
    }
    const rules = (ws: Sheet, amount: string, hasVat: string, paid: string, list: string) => {
      onlyDates(ws, `B${FIRST}:B${LAST}`);
      choose(ws, `E${FIRST}:E${LAST}`, list, "Choose a category from the list. You can change the list on the Setup sheet.");
      onlyAmounts(ws, `${amount}${FIRST}:${amount}${LAST}`);
      choose(ws, `${hasVat}${FIRST}:${hasVat}${LAST}`, '"Yes,No"');
      choose(ws, `${paid}${FIRST}:${paid}${LAST}`, PAID);
      warnWhenFilled(ws, `K${FIRST}:K${LAST}`, `K${FIRST}`);
      ws.pageSetup.printTitlesRow = "4:4";
      ws.autoFilter = `B4:K${LAST}`;
    };
    rules(sales, "F", "G", "I", SALES_LIST);
    rules(exp, "G", "H", "J", EXPENSE_LIST);
    await protect(sales);
    await protect(exp);

    const col = (sheet: string, c: string) => `${sheet}!$${c}$${FIRST}:$${c}$${LAST}`;
    const inMonth = (sheet: string, m: string) => `${col(sheet, "B")},">="&${m}$5,${col(sheet, "B")},"<"&EDATE(${m}$5,1)`;
    const months = (ws: Sheet) => {
      headers(ws, 5, 2, ["", ...Array(12).fill(""), "Year"]);
      for (let m = 0; m < 12; m++) {
        const c = ws.getCell(5, 3 + m);
        c.value = { formula: `EDATE(Setup!$C$5,${m})` } as never;
        c.numFmt = FORMAT.month;
      }
    };
    const monthRow = (ws: Sheet, r: number, label: string, f: (m: string) => string, opts: { bold?: boolean; soft?: boolean } = {}) => {
      text(ws, `B${r}`, label, { bold: opts.bold });
      for (let m = 0; m < 12; m++) calc(ws, `${column(3 + m)}${r}`, f(column(3 + m)), FORMAT.whole, opts);
      calc(ws, `O${r}`, `SUM(C${r}:N${r})`, FORMAT.whole, { bold: true, soft: opts.soft });
    };

    const pl = addSheet(wb, "Profit and loss", { widths: [3, 36, ...Array(12).fill(12.5), 14], landscape: true, freezeRow: 5, freezeCol: 2 });
    banner(pl, "Profit and loss", "Worked out from Sales and Expenses, without VAT if you are registered. Nothing to type here.", 15);
    const flags = `(SUMPRODUCT(--(LEN(${col("Sales", "K")})>0))+SUMPRODUCT(--(LEN(${col("Expenses", "K")})>0)))`;
    calc(pl, "C3", `IF(${flags}=0,"",${flags}&" line(s) need fixing first. Look for red text in the last column of Sales and Expenses.")`, "@", { bold: true, color: COLOR.alert }).border = {};
    months(pl);
    const group = (g: Group, first: number, sheet: "Sales" | "Expenses") => {
      const [amount, vatCol] = sheet === "Sales" ? ["F", "H"] : ["G", "I"];
      for (let i = 0; i < GROUPS[g].rows; i++) {
        const c = `Setup!$F$${GROUPS[g].first + i}`;
        const r = first + i;
        monthRow(pl, r, "", (m) => {
          const where = `${col(sheet, "E")},${c},${inMonth(sheet, m)}`;
          // A name typed twice counts in its first line only.
          return `IF(OR(${c}="",${repeats("F", LISTS[sheet === "Sales" ? "sales" : "expenses"].first, GROUPS[g].first + i)}),0,SUMIFS(${col(sheet, amount)},${where})-SUMIFS(${col(sheet, vatCol)},${where}))`;
        });
        calc(pl, `B${r}`, `${c}&""`, "@");
      }
    };
    const totalOf = (first: number, last: number) => (m: string) => `SUM(${m}${first}:${m}${last})`;
    group("sales", PL.sales, "Sales");
    monthRow(pl, PL.salesTotal, "Total sales", totalOf(PL.sales, PL.salesTotal - 1), { bold: true, soft: true });
    text(pl, `B${PL.direct - 1}`, "Cost of sales", { bold: true, color: COLOR.brand });
    group("direct", PL.direct, "Expenses");
    monthRow(pl, PL.directTotal, "Total cost of sales", totalOf(PL.direct, PL.directTotal - 1), { bold: true, soft: true });
    monthRow(pl, PL.gross, "Gross profit", (m) => `${m}${PL.salesTotal}-${m}${PL.directTotal}`, { bold: true, soft: true });
    text(pl, `B${PL.running - 1}`, "Running costs", { bold: true, color: COLOR.brand });
    group("running", PL.running, "Expenses");
    monthRow(pl, PL.runningTotal, "Total running costs", totalOf(PL.running, PL.runningTotal - 1), { bold: true, soft: true });
    monthRow(pl, PL.net, "Profit before tax", (m) => `${m}${PL.gross}-${m}${PL.runningTotal}`, { bold: true, soft: true });
    text(pl, `B${PL.margin}`, "Profit out of every KES 100 sold");
    for (let c = 3; c <= 15; c++) {
      const m = column(c);
      calc(pl, `${m}${PL.margin}`, `IF(${m}${PL.salesTotal}=0,0,${m}${PL.net}/${m}${PL.salesTotal}*100)`, '0.0;[Red]-0.0;"-"', { bold: c === 15 });
    }
    await protect(pl);

    const owed = addSheet(wb, "Owed and tax", { widths: [3, 46, ...Array(12).fill(12.5), 14], landscape: true, freezeRow: 5, freezeCol: 2 });
    banner(owed, "Owed and tax", "Shown in the month of the sale or cost. Filter the Sales or Expenses sheet to see the lines.", 15);
    months(owed);
    monthRow(owed, 6, "Customers owe you", (m) => `SUMIFS(${col("Sales", "F")},${col("Sales", "I")},"${UNPAID}",${inMonth("Sales", m)})`, { bold: true });
    monthRow(owed, 7, "You owe suppliers", (m) => `SUMIFS(${col("Expenses", "G")},${col("Expenses", "J")},"${UNPAID}",${inMonth("Expenses", m)})`, { bold: true });
    text(owed, "B10", "eTIMS", { bold: true, color: COLOR.brand });
    monthRow(owed, 11, "Costs with no eTIMS invoice number", (m) => `SUMIFS(${col("Expenses", "L")},${inMonth("Expenses", m)})`, { bold: true });
    text(owed, "B14", "VAT estimate", { bold: true, color: COLOR.brand });
    monthRow(owed, 15, "VAT in your sales", (m) => `SUMIFS(${col("Sales", "H")},${inMonth("Sales", m)})`);
    monthRow(owed, 16, "VAT in costs that have an eTIMS invoice", (m) => `SUMIFS(${col("Expenses", "I")},${inMonth("Expenses", m)})-SUMIFS(${col("Expenses", "I")},${col("Expenses", "F")},"",${inMonth("Expenses", m)})`);
    monthRow(owed, 17, "Estimate to pay (minus means a credit)", (m) => `${m}15-${m}16`, { bold: true, soft: true });
    await protect(owed);

    await licenceSheet(wb, true);
    return wb;
  },
};
