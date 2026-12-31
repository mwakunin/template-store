// The retail and hardware pack, and the pharmacy pack. Both run on the same
// stock and sales engine; the pharmacy one adds batches, expiry dates,
// prescriptions and suppliers' credit, the retail one adds customers' debts.
//
// Stock is costed first in, first out: each sale takes the cost of the oldest
// stock still there. So a new delivery never changes the profit of a past month.
import {
  arrivalCols, asOf, batchCols, categoryLines, changeNote, changesTable, costGroups, dateRules, drawExpiring, EXPENSES_HINT,
  expensesTable, expiringTable, fixCol, inMonth, laterCols, laterRules, NOT_PAID, notIn, PAID_BY, paidLater, quoted, Report,
  RUNNING_COSTS, say, Setup, startField, Table, todayField, workingCol, type Col, type Line, type ReportLine,
} from "./blocks";
import {
  addSheet, banner, calc, COLOR, day, FORMAT, headers, input, licenceSheet, newWorkbook, onlyAmounts, onlyDates, protect,
  startSheet, text, type ExcelCheck, type Template,
} from "./kit";

const HAD_IT = "Already had it";
const count = (n: number) => n.toLocaleString("en-KE");
const CREDIT = "On credit";
const PRESCRIPTION = "Prescription only";

interface Demo {
  business: string;
  today: Date;
  products: Line[];
  changes: Line[];
  stockIn: Line[];
  sales: Line[];
  people: Line[];
  peoplePaid: Line[];
  expenses: Line[];
}

interface Kind {
  slug: string;
  title: string;
  what: string;
  pharmacy: boolean;
  /** Reasons stock leaves without being sold. The first two are the pack's own. */
  losses: string[];
  demo: Demo;
  notes: string[];
}

function shop(k: Kind): Template {
  const { pharmacy, demo: d } = k;
  // What each side calls money that comes later.
  const saleLater = pharmacy ? NOT_PAID : CREDIT;
  const buyLater = pharmacy ? CREDIT : NOT_PAID;

  const setup = new Setup(
    [
      { key: "name", label: "Business name", demo: d.business },
      startField(),
      todayField(d.today),
      ...(pharmacy
        ? [{ key: "alert", label: "Warn me this many days before expiry", value: 90, kind: "amount" as const }]
        : [{ key: "till", label: "Till or Paybill, for reminders", demo: "Till 000000" }]),
    ],
    costGroups(pharmacy ? ["Rent", "Salaries and wages", "NSSF and Housing Levy, employer", "Electricity and water", "Licences and permits", ...RUNNING_COSTS.slice(4, 8), ...RUNNING_COSTS.slice(9)] : RUNNING_COSTS),
    [],
    ["Type the first month as its first day, like 1/1/2027.", "Blank categories are spare. Fill them in if you need more."],
  );
  const today = setup.ref("today");

  const isLoss = (ref: string) => `OR(${k.losses.map((l) => `${ref}="${l}"`).join(",")})`;
  const only = <T,>(when: boolean, items: () => T[]): T[] => (when ? items() : []);

  // --- Tables ---------------------------------------------------------------
  const products: Table = new Table("Products", 300, [
    { key: "name", label: "Product", width: 34, kind: "text" },
    ...only<Col>(pharmacy, () => [{ key: "legal", label: "Who may buy", width: 19, kind: "pick", list: quoted([PRESCRIPTION, "Pharmacy only", "General sale"]) }]),
    { key: "unit", label: "Sold in", width: 12, kind: "text" },
    { key: "per", label: "Units in a pack", width: 11, kind: "count", note: changeNote },
    { key: "price", label: "First price for one", width: 13, kind: "money", note: changeNote },
    { key: "packPrice", label: "First price for a pack", width: 13, kind: "money", note: changeNote },
    { key: "now", label: "Price for one today", width: 13, kind: "calc", f: (r) => `IF(${products.at("name", r)}="",0,${asOf(changes, "price", products.at("name", r), today, `N(${products.at("price", r)})`)})` },
    { key: "reorder", label: "Order when down to", width: 13, kind: "count" },
    { key: "came", label: "Came in", width: 11, kind: "calc", format: FORMAT.count, f: (r) => `IF(${products.at("name", r)}="",0,SUMIFS(${stockIn.all("units")},${stockIn.all("item")},${products.at("name", r)}))` },
    { key: "went", label: "Went out", width: 11, kind: "calc", format: FORMAT.count, f: (r) => `IF(${products.at("name", r)}="",0,SUMIFS(${sales.all("units")},${sales.all("item")},${products.at("name", r)}))` },
    { key: "left", label: "In stock", width: 11, kind: "calc", format: FORMAT.count, bold: true, f: (r) => `${products.at("came", r)}-${products.at("went", r)}` },
    { key: "value", label: "Stock at cost (KES)", width: 15, kind: "calc", f: (r) => `IF(${products.at("name", r)}="",0,ROUND(SUMIFS(${stockIn.all("cost")},${stockIn.all("item")},${products.at("name", r)})-SUMIFS(${sales.all("cogs")},${sales.all("item")},${products.at("name", r)}),2))` },
    {
      key: "margin", label: "Profit in the price", width: 12, kind: "calc", format: '0.0%;[Red]-0.0%;',
      f: (r) => `IF(OR(${products.at("came", r)}=0,${products.at("now", r)}=0),0,1-SUMIFS(${stockIn.all("cost")},${stockIn.all("item")},${products.at("name", r)})/${products.at("came", r)}/${products.at("now", r)})`,
    },
    {
      key: "order", label: "Order", width: 14, kind: "calc", format: "@", warn: true,
      f: (r) => `IF(${products.at("name", r)}="","",IF(${products.at("left", r)}<=0,"Out of stock",IF(AND(${products.at("reorder", r)}<>"",${products.at("left", r)}<=${products.at("reorder", r)}),"Order now","")))`,
    },
    fixCol(() => products, (r) => [
      [`${products.at("name", r)}=""`, "Add the product name"],
      [`COUNTIF(${products.all("name")},${products.at("name", r)})>1`, "This product is listed twice"],
      ...only<[string, string]>(pharmacy, () => [[`${products.at("legal", r)}=""`, "Pick who may buy it"]]),
      [`AND(${products.at("price", r)}="",${products.at("packPrice", r)}="")`, "Add a price"],
      [`AND(${products.at("packPrice", r)}<>"",${products.at("per", r)}="")`, "Add the units in a pack"],
    ], 28),
  ]);

  const changes = changesTable(setup, {
    label: "Product", list: () => products.all("name"), from: "Products",
    values: [{ key: "price", label: "New price for one", kind: "money" }, { key: "packPrice", label: "New price for a pack", kind: "money" }, { key: "per", label: "New units in a pack", kind: "count" }],
  });

  // Each line finds its product once, in a hidden column, and reads from there.
  const pos = (t: () => Table): Col => workingCol("pos", (r) => `IF(${t().at("item", r)}="",0,IFERROR(MATCH(${t().at("item", r)},${products.all("name")},0),0))`);
  const ofProduct = (t: Table, r: number, key: string, none = "0") => `IF(${t.at("pos", r)}=0,${none},INDEX(${products.all(key)},MAX(1,${t.at("pos", r)})))`;
  /** A price or pack size as it was on the line's own date. */
  const onDate = (t: () => Table, key: string): Col => workingCol(key, (r) => `IF(${t().at("pos", r)}=0,0,${asOf(changes, key, t().at("item", r), t().at("date", r), ofProduct(t(), r, key))})`);

  const itemRules = (t: Table, r: number): [string, string][] => [
    [`${t.at("item", r)}=""`, "Pick a product"],
    [`${t.at("pos", r)}=0`, "Product not on Products"],
    [`${t.at("by", r)}=""`, "Pick Unit or Pack"],
    [`AND(${t.at("by", r)}="Pack",${t.at("per", r)}=0)`, "Add units in a pack on Products"],
    [`${t.at("qty", r)}=""`, "Add how many"],
  ];
  const units = (t: Table, r: number) => `IF(OR(${t.at("item", r)}="",${t.at("qty", r)}=""),0,${t.at("qty", r)}*IF(${t.at("by", r)}="Pack",${t.at("per", r)},1))`;

  const batches = pharmacy
    ? batchCols(() => stockIn, {
        all: (r) => `SUMIFS(${sales.all("units")},${sales.all("item")},${stockIn.at("item", r)})`,
        before: (r, day) => `SUMIFS(${sales.all("units")},${sales.all("item")},${stockIn.at("item", r)},${sales.all("date")},"<"&${day})`,
      }, today, setup.ref("alert"))
    : null;
  const stockIn: Table = new Table("Stock in", 1_500, [
    { key: "date", label: "Date", width: 14, kind: "date" },
    pharmacy
      ? { key: "supplier", label: "Supplier", width: 26, kind: "pick", list: () => people.all("name"), help: "Add the supplier on the Suppliers sheet first." }
      : { key: "supplier", label: "Supplier", width: 26, kind: "text" },
    { key: "item", label: "Product", width: 34, kind: "pick", list: products.all("name"), help: "Add the product on the Products sheet first." },
    ...only<Col>(pharmacy, () => [{ key: "batch", label: "Batch no.", width: 13, kind: "code" }, { key: "expiry", label: "Expiry date", width: 14, kind: "date" }]),
    { key: "by", label: "Unit or pack", width: 10, kind: "pick", list: quoted(["Unit", "Pack"]) },
    { key: "qty", label: "How many", width: 10, kind: "count" },
    { key: "cost", label: "Cost of all (KES)", width: 14, kind: "money" },
    { key: "etims", label: "eTIMS invoice no.", width: 17, kind: "code" },
    { key: "paid", label: "Paid by", width: 15, kind: "pick", list: quoted(["Cash", "M-Pesa", "Bank", buyLater, HAD_IT]) },
    ...only(!pharmacy, () => laterCols(["Cash", "M-Pesa", "Bank"])),
    { key: "units", label: "Units", width: 10, kind: "calc", format: FORMAT.count, f: (r) => units(stockIn, r) },
    { key: "each", label: "Cost of one", width: 12, kind: "calc", f: (r) => `IF(${stockIn.at("units", r)}=0,0,N(${stockIn.at("cost", r)})/${stockIn.at("units", r)})` },
    ...only<Col>(pharmacy, () => [
      batches!.remain,
      { key: "due", label: "Pay by", width: 14, kind: "calc", format: FORMAT.date, f: (r) => `IF(OR(${stockIn.at("date", r)}="",${stockIn.at("paid", r)}<>"${CREDIT}"),"",${stockIn.at("date", r)}+${people.find(stockIn.at("supplier", r), "name", "days")})` }]),
    fixCol(() => stockIn, (r) => [
      ...dateRules(setup, stockIn, r),
      ...itemRules(stockIn, r),
      [`${stockIn.at("cost", r)}=""`, "Add the cost"],
      ...only<[string, string]>(pharmacy, () => [
        [`${stockIn.at("expiry", r)}=""`, "Add the expiry date"],
        [`${stockIn.at("expiry", r)}<=${stockIn.at("date", r)}`, "Expired when it came in"]]),
      [`${stockIn.at("paid", r)}=""`, "Pick how it was paid"],
      ...only<[string, string]>(pharmacy, () => [[`AND(${stockIn.at("paid", r)}="${CREDIT}",${notIn(people.all("name"), stockIn.at("supplier", r))})`, "Pick a supplier from Suppliers"]]),
      ...(batches ? batches.rules(r) : laterRules(stockIn, r, "paid")),
    ], 34),
    pos(() => stockIn),
    onDate(() => stockIn, "per"),
    ...(batches?.hidden ?? arrivalCols(() => stockIn)),
  ]);

  // What the first Q units of a product cost, oldest delivery first.
  const costOf = (r: number, q: string) => {
    const [item, before, came, each] = ["item", "before", "units", "each"].map((c) => stockIn.all(c));
    return `SUMPRODUCT((${item}=${sales.at("item", r)})*(${q}>${before})*${each}*((${q}>=${before}+${came})*${came}+(${q}<${before}+${came})*(${q}-${before})))`;
  };
  const sales: Table = new Table("Sales", 3_000, [
    { key: "date", label: "Date", width: 14, kind: "date" },
    { key: "item", label: "Product", width: 34, kind: "pick", list: products.all("name"), help: "Add the product on the Products sheet first." },
    { key: "by", label: "Unit or pack", width: 10, kind: "pick", list: quoted(["Unit", "Pack"]) },
    { key: "qty", label: "How many", width: 10, kind: "count" },
    { key: "price", label: "Price, only if different", width: 14, kind: "money" },
    { key: "how", label: "Paid by, or why it left", width: 18, kind: "pick", list: quoted([...PAID_BY, saleLater, ...k.losses]) },
    ...only(pharmacy, () => laterCols(PAID_BY)),
    pharmacy
      ? { key: "ref", label: "Prescription no.", width: 18, kind: "code" }
      : { key: "ref", label: "Customer, if on credit", width: 24, kind: "pick", list: () => people.all("name"), help: "Add the customer on the Customers sheet first." },
    {
      key: "amount", label: "Amount (KES)", width: 14, kind: "calc", bold: true,
      f: (r) => {
        const [item, by] = [sales.at("item", r), sales.at("by", r)];
        const list = (c: string) => sales.at(`${c}List`, r);
        return `IF(OR(${item}="",${sales.at("qty", r)}="",${isLoss(sales.at("how", r))}),0,ROUND(${sales.at("qty", r)}*IF(${sales.at("price", r)}<>"",${sales.at("price", r)},IF(${by}="Pack",IF(${list("packPrice")}>0,${list("packPrice")},${list("price")}*${sales.at("per", r)}),${list("price")})),2))`;
      },
    },
    { key: "units", label: "Units", width: 10, kind: "calc", format: FORMAT.count, f: (r) => units(sales, r) },
    { key: "cogs", label: "What it cost you", width: 13, kind: "calc", f: (r) => `IF(${sales.at("units", r)}=0,0,ROUND(ROUND(${costOf(r, sales.at("soFar", r))},2)-SUMIFS(${sales.above("cogs", r)},${sales.above("item", r)},${sales.at("item", r)}),2))` },
    fixCol(() => sales, (r) => [
      ...dateRules(setup, sales, r),
      ...itemRules(sales, r),
      [`${sales.at("how", r)}=""`, "Pick how it was paid"],
      [`AND(${sales.at("amount", r)}=0,NOT(${isLoss(sales.at("how", r))}))`, "Add a price"],
      ...only<[string, string]>(pharmacy, () => [[`AND(${sales.at("ref", r)}="",NOT(${isLoss(sales.at("how", r))}),${ofProduct(sales, r, "legal", '""')}="${PRESCRIPTION}")`, "Write the prescription number"]]),
      ...only<[string, string]>(!pharmacy, () => [[`AND(${sales.at("how", r)}="${CREDIT}",${notIn(people.all("name"), sales.at("ref", r))})`, "Pick the customer"]]),
      [`${sales.at("wentBy", r)}>${sales.at("cameBy", r)}`, "More than you had in stock"],
      ...only(pharmacy, () => laterRules(sales, r, "how")),
    ], 30),
    pos(() => sales),
    onDate(() => sales, "per"),
    { ...onDate(() => sales, "price"), key: "priceList" },
    { ...onDate(() => sales, "packPrice"), key: "packPriceList" },
    workingCol("soFar", (r) => `IF(${sales.at("units", r)}=0,0,SUMIFS(${sales.upTo("units", r)},${sales.upTo("item", r)},${sales.at("item", r)}))`),
    // What had gone and what had come by the day of the sale, so a later delivery can't hide that there was too little.
    workingCol("when", (r) => `N(${sales.at("date", r)})`),
    workingCol("wentBy", (r) => `IF(${sales.at("units", r)}=0,0,${sales.at("units", r)}+SUMIFS(${sales.all("units")},${sales.all("item")},${sales.at("item", r)},${sales.all("when")},"<"&${sales.at("when", r)})+SUMIFS(${sales.above("units", r)},${sales.above("item", r)},${sales.at("item", r)},${sales.above("when", r)},${sales.at("when", r)}))`),
    workingCol("cameBy", (r) => `IF(${sales.at("units", r)}=0,0,SUMIFS(${stockIn.all("units")},${stockIn.all("item")},${sales.at("item", r)},${stockIn.all("when")},"<="&${sales.at("when", r)}))`),
  ]);

  // Suppliers for a pharmacy, customers for a shop: the same running account.
  const bought = pharmacy
    ? { t: stockIn, who: "supplier", amount: "cost", how: "paid" }
    : { t: sales, who: "ref", amount: "amount", how: "how" };
  const credit = (r: number, more = "") => `SUMIFS(${bought.t.all(bought.amount)},${bought.t.all(bought.who)},${people.at("name", r)},${bought.t.all(bought.how)},"${CREDIT}"${more})`;
  const paidIn = (r: number) => `SUMIFS(${peoplePaid.all("amount")},${peoplePaid.all("who")},${people.at("name", r)})`;
  const people: Table = new Table(pharmacy ? "Suppliers" : "Customers", pharmacy ? 100 : 200, [
    { key: "name", label: pharmacy ? "Supplier" : "Customer", width: 30, kind: "text" },
    { key: "phone", label: "Phone", width: 16, kind: "code" },
    pharmacy ? { key: "days", label: "Days they give you to pay", width: 14, kind: "count" } : { key: "limit", label: "Most they may owe", width: 14, kind: "money" },
    { key: "open", label: pharmacy ? "You owed them at the start" : "They owed you at the start", width: 16, kind: "money" },
    { key: "bought", label: "Bought on credit", width: 15, kind: "calc", f: (r) => `IF(${people.at("name", r)}="",0,${credit(r)})` },
    { key: "paid", label: "Paid", width: 15, kind: "calc", f: (r) => `IF(${people.at("name", r)}="",0,${paidIn(r)})` },
    { key: "owes", label: pharmacy ? "You owe" : "Owes you", width: 15, kind: "calc", bold: true, f: (r) => `${people.at("open", r)}+${people.at("bought", r)}-${people.at("paid", r)}` },
    {
      key: "late", label: pharmacy ? "Overdue now" : "Older than 30 days", width: 15, kind: "calc",
      f: (r) => `IF(${people.at("name", r)}="",0,MAX(0,${people.at("open", r)}+${credit(r, pharmacy ? `,${stockIn.all("due")},"<"&${today}` : `,${sales.all("date")},"<"&${today}-30`)}-${people.at("paid", r)}))`,
    },
    ...only<Col>(!pharmacy, () => [
      { key: "note", label: "Watch", width: 16, kind: "calc", format: "@", warn: true, f: (r) => `IF(AND(${people.at("limit", r)}<>"",${people.at("owes", r)}>${people.at("limit", r)}),"Over the limit","")` },
      { key: "message", label: "Reminder to send on WhatsApp or SMS", width: 108, kind: "calc", format: "@", f: (r) => `IF(OR(${people.at("name", r)}="",${people.at("owes", r)}<=0),"","Hello "&${people.at("name", r)}&", your balance at "&${setup.ref("name")}&" is KES "&TEXT(${people.at("owes", r)},"#,##0")&"."&IF(${setup.ref("till")}="",""," Please pay to "&${setup.ref("till")}&".")&" Thank you.")` }]),
    fixCol(() => people, (r) => [
      [`${people.at("name", r)}=""`, "Add the name"],
      [`COUNTIF(${people.all("name")},${people.at("name", r)})>1`, "This name is listed twice"],
    ]),
  ]);
  const peoplePaid: Table = new Table(pharmacy ? "Suppliers paid" : "Debts paid", 1_000, [
    { key: "date", label: "Date", width: 14, kind: "date" },
    { key: "who", label: pharmacy ? "Supplier" : "Customer", width: 30, kind: "pick", list: people.all("name") },
    { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
    { key: "paid", label: "Paid by", width: 14, kind: "pick", list: quoted(["Cash", "M-Pesa", "Bank"]) },
    { key: "ref", label: "M-Pesa code or reference", width: 24, kind: "code" },
    fixCol(() => peoplePaid, (r) => [
      ...dateRules(setup, peoplePaid, r),
      [notIn(people.all("name"), peoplePaid.at("who", r)), `Pick a name from ${people.sheet}`],
      [`${peoplePaid.at("amount", r)}=""`, "Add the amount"],
      [`${peoplePaid.at("paid", r)}=""`, "Pick how it was paid"],
    ]),
  ]);
  const expenses = expensesTable(setup, { later: true });

  const expiring = expiringTable(() => stockIn, today, "Take off the shelf and record as Expired");

  // --- Profit and loss --------------------------------------------------------
  const sold = (m: string) => `SUMIFS(${sales.all("amount")},${inMonth(sales, m)})`;
  const lostTo = (reason: string) => (m: string) => `SUMIFS(${sales.all("cogs")},${sales.all("how")},"${reason}",${inMonth(sales, m)})`;
  const pl: Report = new Report("Profit and loss", [
    { key: "sales", label: "Sales", strong: true, f: sold },
    { key: "cogs", label: "What the stock you sold cost", f: (m) => `SUMIFS(${sales.all("cogs")},${inMonth(sales, m)})-${pl.sum("lost0", `lost${k.losses.length - 1}`, m)}` },
    { key: "gross", label: "Gross profit", strong: true, f: (m) => `${pl.ref("sales", m)}-${pl.ref("cogs", m)}` },
    { key: "margin", label: "Gross profit out of every KES 100 sold", format: FORMAT.whole, f: (m) => `IF(${pl.ref("sales", m)}=0,0,${pl.ref("gross", m)}/${pl.ref("sales", m)}*100)`, year: (c) => `IF(${pl.ref("sales", c)}=0,0,${pl.ref("gross", c)}/${pl.ref("sales", c)}*100)` },
    { heading: "Stock that left without being sold, at cost" },
    ...k.losses.map((l, i): ReportLine => ({ key: `lost${i}`, label: l, f: lostTo(l) })),
    { heading: "Running costs" },
    ...categoryLines(setup, "running", expenses),
    { key: "running", label: "Total running costs", strong: true, f: (m) => pl.sum("running0", "running17", m) },
    { key: "net", label: "Profit before tax", strong: true, f: (m) => `${pl.ref("gross", m)}-${pl.sum("lost0", `lost${k.losses.length - 1}`, m)}-${pl.ref("running", m)}` },
    { heading: "Not in the profit" },
    { key: "bought", label: "Stock bought", f: (m) => `SUMIFS(${stockIn.all("cost")},${inMonth(stockIn, m)})-SUMIFS(${stockIn.all("cost")},${stockIn.all("paid")},"${HAD_IT}",${inMonth(stockIn, m)})` },
    pharmacy
      // Every sale still unpaid on the month's last day, so a payment changes only the months from its own date.
      ? { key: "later", label: "Sales not paid by the end of the month", year: "none", f: (m) => { const upTo = `SUMIFS(${sales.all("amount")},${sales.all("how")},"${NOT_PAID}",${sales.all("date")},"<"&EDATE(${m}$5,1)`; return `IF(${m}$5>${today},0,${upTo})-${upTo},${sales.all("laterOn")},"<"&EDATE(${m}$5,1),${sales.all("laterOn")},">0"))`; } }
      : { key: "later", label: "Sold on credit", f: (m) => `SUMIFS(${sales.all("amount")},${sales.all("how")},"${CREDIT}",${inMonth(sales, m)})` },
    ...categoryLines(setup, "other", expenses),
  ]);

  // --- Day end ------------------------------------------------------------------
  const DAY = "Day end";
  const methods = [...PAID_BY];
  const thatDay = (t: Table, amount: string, how: string, m: string) => `SUMIFS(${t.all(amount)},${t.all("date")},$C$4,${t.all(how)},${m}$6)`;
  // Money for an older line that moved on this day.
  const settled = (t: Table, amount: string, how: string, m: string) => paidLater(t, amount, how, "$C$4", `${m}$6`);
  const dayLines: [string, 1 | -1, (m: string) => string][] = [
    ["Sales", 1, (m) => thatDay(sales, "amount", "how", m)],
    pharmacy
      ? ["Paid for earlier sales", 1, (m) => settled(sales, "amount", "how", m)]
      : ["Customers paid their debts", 1, (m) => thatDay(peoplePaid, "amount", "paid", m)],
    ["Stock paid for", -1, (m) => `${thatDay(stockIn, "cost", "paid", m)}${pharmacy ? "" : `+${settled(stockIn, "cost", "paid", m)}`}`],
    ...only<[string, 1 | -1, (m: string) => string]>(pharmacy, () => [["Suppliers paid", -1, (m) => thatDay(peoplePaid, "amount", "paid", m)]]),
    ["Expenses paid", -1, (m) => `${thatDay(expenses, "amount", "paid", m)}+${settled(expenses, "amount", "paid", m)}`],
  ];
  const DAY_NET = 7 + dayLines.length;
  const tables = [products, changes, stockIn, sales, people, peoplePaid, expenses];

  // --- Checks -----------------------------------------------------------------
  // First in, first out, worked out here with a plain queue instead of formulas.
  const was = (l: Line, key: string) => {
    const change = d.changes.filter((c) => c.item === l.item && c[key] !== undefined && c.date! <= l.date!).at(-1);
    return (change ?? d.products.find((p) => p.name === l.item)!)[key] as number | undefined;
  };
  const unitsOf = (l: Line) => (l.qty as number) * (l.by === "Pack" ? was(l, "per")! : 1);
  const queue = new Map<string, { units: number; each: number }[]>();
  for (const l of d.stockIn) {
    const q = queue.get(l.item as string) ?? [];
    q.push({ units: unitsOf(l), each: (l.cost as number) / unitsOf(l) });
    queue.set(l.item as string, q);
  }
  const listPrice = (l: Line) => (l.price as number) ?? (l.by === "Pack" ? was(l, "packPrice") ?? was(l, "price")! * was(l, "per")! : was(l, "price")!);
  const done = d.sales.map((l) => {
    let need = unitsOf(l);
    let cost = 0;
    for (const layer of queue.get(l.item as string)!) {
      const take = Math.min(need, layer.units);
      layer.units -= take; need -= take; cost += take * layer.each;
    }
    if (need > 0) throw new Error(`The demo sells more ${l.item} than it has`);
    const lost = k.losses.includes(l.how as string);
    return { month: (l.date as Date).getUTCMonth(), how: l.how as string, amount: lost ? 0 : (l.qty as number) * listPrice(l), cost, lost, ref: l.ref };
  });
  const add = <T,>(rows: T[], f: (x: T) => number) => rows.reduce((t, x) => t + f(x), 0);
  const running = (m: number) => add(d.expenses.filter((e) => (e.date as Date).getUTCMonth() === m && !["Owner took money out", "Equipment bought"].includes(e.cat as string)), (e) => e.amount as number);
  const month = (m: number) => {
    const rows = done.filter((x) => x.month === m);
    const amount = add(rows, (x) => x.amount);
    const cost = add(rows.filter((x) => !x.lost), (x) => x.cost);
    return { amount, cost, net: amount - add(rows, (x) => x.cost) - running(m) };
  };
  const demoChecks: ExcelCheck[] = [{
    name: "demo profit, stock and debts agree with a separate sum",
    set: [],
    expect: [
      ...[0, 1].flatMap((m) => [
        { ...pl.cell("sales", m), value: month(m).amount },
        { ...pl.cell("cogs", m), value: month(m).cost },
        { ...pl.cell("net", m), value: month(m).net },
      ]),
      { ...pl.cell("net", 12), value: month(0).net + month(1).net },
      ...d.products.map((p, i) => ({ ...products.cell("value", i + 1), value: add(queue.get(p.name as string) ?? [], (q) => q.units * q.each) })),
      ...d.products.map((p, i) => ({ ...products.cell("left", i + 1), value: add(queue.get(p.name as string) ?? [], (q) => q.units) })),
      ...d.people.map((p, i) => ({
        ...people.cell("owes", i + 1),
        value: ((p.open as number) ?? 0) - add(d.peoplePaid.filter((x) => x.who === p.name), (x) => x.amount as number)
          + (pharmacy ? add(d.stockIn.filter((x) => x.supplier === p.name && x.paid === CREDIT), (x) => x.cost as number) : add(done.filter((x) => x.ref === p.name && x.how === CREDIT), (x) => x.amount)),
      })),
      { sheet: "Profit and loss", cell: "C3", value: "" },
    ],
  }];

  const P = products;
  // 10 at KES 10, then 10 at KES 20, then 10 at KES 50 after the sales: a later delivery must not change them.
  const base = { ...(pharmacy ? { legal: "General sale" } : {}) };
  const stock = (line: number, date: string, item: string, by: string, qty: number, cost: number, rest: Record<string, string | number> = {}) =>
    stockIn.type(line, { date, item, by, qty, cost, paid: "Cash", ...(pharmacy ? { expiry: "2028-01-31" } : {}), ...rest });
  const checks: ExcelCheck[] = [
    {
      name: "sales take the oldest cost first, across two deliveries",
      set: [
        ...P.type(1, { name: "Soap", unit: "bar", per: 5, price: 30, packPrice: 140, reorder: 7, ...base }),
        ...stock(1, "2027-01-02", "Soap", "Unit", 10, 100),
        ...stock(2, "2027-02-01", "Soap", "Pack", 2, 200),
        ...sales.type(1, { date: "2027-01-05", item: "Soap", by: "Unit", qty: 4, how: "Cash" }),
        ...sales.type(2, { date: "2027-02-05", item: "Soap", by: "Pack", qty: 2, how: "M-Pesa" }),
      ],
      expect: [
        { ...sales.cell("amount", 1), value: 120 }, { ...sales.cell("cogs", 1), value: 40 },
        // 6 left at KES 10, then 4 at KES 20.
        { ...sales.cell("amount", 2), value: 280 }, { ...sales.cell("cogs", 2), value: 140 },
        { ...P.cell("left", 1), value: 6 }, { ...P.cell("value", 1), value: 120 }, { ...P.cell("order", 1), value: "Order now" },
        { ...pl.cell("gross", 0), value: 80 }, { ...pl.cell("gross", 1), value: 140 },
        { ...sales.cell("fix", 1), value: "" }, { ...stockIn.cell("fix", 1), value: "" }, { ...P.cell("fix", 1), value: "" },
      ],
    },
    {
      name: "a later delivery leaves past profit alone, and the last lines work",
      set: [
        ...stock(stockIn.rows, "2027-03-01", "Soap", "Unit", 10, 500),
        ...sales.type(sales.rows, { date: "2027-03-02", item: "Soap", by: "Unit", qty: 8, price: 100, how: "Bank" }),
      ],
      expect: [
        { ...pl.cell("gross", 0), value: 80 }, { ...pl.cell("gross", 1), value: 140 },
        { ...sales.cell("amount", sales.rows), value: 800 },
        // 6 at KES 20, then 2 at KES 50.
        { ...sales.cell("cogs", sales.rows), value: 220 },
        { ...P.cell("value", 1), value: 400 },
      ],
    },
    {
      name: "stock lost costs money but is not a sale, and missing stock is flagged",
      set: [
        ...sales.type(3, { date: "2027-01-06", item: "Soap", by: "Unit", qty: 1, how: k.losses[0] }),
        ...sales.type(4, { date: "2027-01-07", item: "Soap", by: "Unit", qty: 90, how: "Cash" }),
        ...sales.type(5, { date: "2027-01-07", item: "Soap", by: "Unit", qty: 1 }),
      ],
      expect: [
        { ...sales.cell("amount", 3), value: 0 }, { ...pl.cell("lost0", 0), value: 20 },
        { ...sales.cell("fix", 4), value: "More than you had in stock" },
        { ...sales.cell("fix", 5), value: "Pick how it was paid" },
      ],
    },
    pharmacy
      ? {
          name: "the earliest expiry is used first, suppliers fall overdue, prescriptions are asked for",
          set: [
            { ...setup.cell("today"), value: "2027-06-30" },
            ...people.type(1, { name: "Example Pharma", days: 30, open: 500 }),
            ...P.type(2, { name: "Amoxicillin 500 mg", per: 10, price: 15, legal: PRESCRIPTION }),
            ...stockIn.type(3, { date: "2027-06-01", item: "Amoxicillin 500 mg", supplier: "Example Pharma", batch: "B2", expiry: "2027-12-31", by: "Unit", qty: 20, cost: 100, paid: CREDIT }),
            ...stockIn.type(4, { date: "2027-05-01", item: "Amoxicillin 500 mg", supplier: "Example Pharma", batch: "B1", expiry: "2027-07-31", by: "Unit", qty: 20, cost: 120, paid: CREDIT }),
            ...sales.type(6, { date: "2027-06-02", item: "Amoxicillin 500 mg", by: "Unit", qty: 15, how: "Cash" }),
          ],
          expect: [
            { ...sales.cell("fix", 6), value: "Write the prescription number" },
            { ...stockIn.cell("remain", 3), value: 20 }, { ...stockIn.cell("remain", 4), value: 5 },
            { ...expiring.cell("batch", 1), value: "B1" }, { ...expiring.cell("days", 1), value: 31 }, { ...expiring.cell("value", 1), value: 30 },
            { ...expiring.cell("item", 2), value: "" },
            { ...people.cell("owes", 1), value: 720 }, { ...people.cell("late", 1), value: 620 },
          ],
        }
      : {
          name: "credit customers, their limit and what is overdue",
          set: [
            { ...setup.cell("today"), value: "2027-04-30" },
            ...people.type(1, { name: "Wanjiku Kiosk", limit: 500, open: 300 }),
            ...stock(3, "2027-03-03", "Soap", "Unit", 200, 2_000),
            ...sales.type(6, { date: "2027-03-05", item: "Soap", by: "Unit", qty: 10, how: CREDIT, ref: "Wanjiku Kiosk" }),
            ...sales.type(7, { date: "2027-04-20", item: "Soap", by: "Unit", qty: 5, how: CREDIT, ref: "Wanjiku Kiosk" }),
            ...sales.type(8, { date: "2027-04-20", item: "Soap", by: "Unit", qty: 5, how: CREDIT }),
            ...peoplePaid.type(1, { date: "2027-04-21", who: "Wanjiku Kiosk", amount: 200, paid: "M-Pesa" }),
          ],
          expect: [
            { ...people.cell("owes", 1), value: 550 }, { ...people.cell("late", 1), value: 400 }, { ...people.cell("note", 1), value: "Over the limit" },
            { ...sales.cell("fix", 8), value: "Pick the customer" },
          ],
        },
    {
      name: "day end adds up the till",
      set: [
        { sheet: DAY, cell: "C4", value: "2027-01-05" },
        ...expenses.type(1, { date: "2027-01-05", cat: "Rent", amount: 50, paid: "Cash" }),
        { sheet: DAY, cell: `C${DAY_NET + 2}`, value: 1_000 }, { sheet: DAY, cell: `C${DAY_NET + 4}`, value: 1_060 },
      ],
      expect: [
        { sheet: DAY, cell: "C7", value: 120 }, { sheet: DAY, cell: `C${DAY_NET}`, value: 70 },
        { sheet: DAY, cell: `C${DAY_NET + 3}`, value: 1_070 }, { sheet: DAY, cell: `C${DAY_NET + 5}`, value: -10 },
      ],
    },
    {
      name: "a new price or pack size starts on its day and leaves older lines alone",
      set: [
        { ...setup.cell("today"), value: "2027-06-30" },
        ...changes.type(1, { date: "2027-03-10", item: "Soap", price: 40, per: 6 }),
        ...changes.type(2, { date: "2027-04-01", item: "Soap", packPrice: 200 }),
        ...changes.type(changes.rows, { date: "2027-05-01", item: "Soap", price: 45 }),
        ...sales.type(9, { date: "2027-03-09", item: "Soap", by: "Unit", qty: 1, how: "Cash" }),
        ...sales.type(10, { date: "2027-03-10", item: "Soap", by: "Unit", qty: 1, how: "Cash" }),
        ...sales.type(11, { date: "2027-03-10", item: "Soap", by: "Pack", qty: 1, how: "Cash" }),
        ...sales.type(12, { date: "2027-04-02", item: "Soap", by: "Pack", qty: 1, how: "Cash" }),
        ...stock(5, "2027-03-10", "Soap", "Pack", 1, 90),
      ],
      expect: [
        // Bought and sold in packs of 5, at the first prices.
        { ...sales.cell("amount", 1), value: 120 }, { ...sales.cell("amount", 2), value: 280 }, { ...sales.cell("units", 2), value: 10 }, { ...stockIn.cell("units", 2), value: 10 },
        { ...sales.cell("amount", 9), value: 30 }, { ...sales.cell("amount", 10), value: 40 },
        { ...sales.cell("amount", 11), value: 140 }, { ...sales.cell("units", 11), value: 6 }, { ...stockIn.cell("units", 5), value: 6 },
        { ...sales.cell("amount", 12), value: 200 }, { ...P.cell("now", 1), value: 45 }, { ...changes.cell("fix", 1), value: "" },
      ],
    },
    {
      name: "deliveries are used by date, even when they are typed in the wrong order",
      set: [
        ...P.type(3, { name: "Rope", price: 30, ...base }),
        ...stock(6, "2027-02-01", "Rope", "Unit", 10, 200), ...stock(7, "2027-01-01", "Rope", "Unit", 10, 100),
        ...sales.type(13, { date: "2027-02-02", item: "Rope", by: "Unit", qty: 5, how: "Cash" }),
      ],
      expect: [{ ...sales.cell("cogs", 13), value: 50 }, { ...P.cell("value", 3), value: 250 }],
    },
    pharmacy
      ? {
          name: "a batch that came later can't have been used earlier",
          set: [
            ...P.type(4, { name: "Syrup", price: 50, ...base }), ...P.type(5, { name: "Balm", price: 50, ...base }),
            ...stock(8, "2027-01-01", "Syrup", "Unit", 10, 100, { batch: "LATE", expiry: "2027-12-31" }),
            ...stock(9, "2027-02-01", "Syrup", "Unit", 10, 100, { batch: "SOON", expiry: "2027-08-15" }),
            ...sales.type(14, { date: "2027-01-02", item: "Syrup", by: "Unit", qty: 9, how: "Cash" }),
            ...sales.type(15, { date: "2027-03-02", item: "Syrup", by: "Unit", qty: 3, how: "Cash" }),
            ...stock(10, "2027-03-01", "Balm", "Unit", 10, 100),
            ...sales.type(16, { date: "2027-02-01", item: "Balm", by: "Unit", qty: 1, how: "Cash" }),
          ],
          expect: [
            // January's 9 came from the only batch there was. March's 3 came from the one that expires first.
            { ...stockIn.cell("remain", 8), value: 1 }, { ...stockIn.cell("remain", 9), value: 7 },
            { ...stockIn.cell("fix", 9), value: "" }, { ...stockIn.cell("fix", 10), value: "Used before it came? Check dates" },
          ],
        }
      : {
          name: "a changed price moves what a credit customer owes from that day only",
          set: [
            ...sales.type(14, { date: "2027-05-02", item: "Soap", by: "Unit", qty: 2, how: CREDIT, ref: "Wanjiku Kiosk" }),
          ],
          // 550 before, then 20 April's 5 bars at 40 instead of 30, and 2 at 45.
          expect: [{ ...people.cell("owes", 1), value: 690 }],
        },
    {
      name: "money for an older line is counted on the day it moved",
      set: [
        ...stock(11, "2027-07-05", "Rope", "Unit", 10, 300, pharmacy ? {} : { paid: NOT_PAID, laterOn: "2027-07-10", laterBy: "Cash" }),
        ...sales.type(17, { date: "2027-07-05", item: "Rope", by: "Unit", qty: 4, ...(pharmacy ? { how: NOT_PAID, laterOn: "2027-07-10", laterBy: "Cash" } : { how: "Cash" }) }),
        ...expenses.type(2, { date: "2027-07-05", cat: "Rent", amount: 70, paid: NOT_PAID, laterOn: "2027-07-10", laterBy: "Cash" }),
        ...expenses.type(3, { date: "2027-07-05", cat: "Rent", amount: 5, paid: "Cash", laterOn: "2027-07-10", laterBy: "Cash" }),
        { sheet: DAY, cell: "C4", value: "2027-07-10" },
      ],
      expect: [
        { sheet: DAY, cell: "C8", value: pharmacy ? 120 : 0 }, { sheet: DAY, cell: "C9", value: pharmacy ? 0 : -300 }, { sheet: DAY, cell: `C${DAY_NET}`, value: pharmacy ? 50 : -370 },
        { ...pl.cell("sales", 6), value: 120 },
        { ...expenses.cell("fix", 2), value: "" }, { ...expenses.cell("fix", 3), value: `Paid later is for ${NOT_PAID}` },
      ],
    },
    {
      name: "and not on the day of the sale or delivery",
      set: [{ sheet: DAY, cell: "C4", value: "2027-07-05" }],
      expect: [
        { sheet: DAY, cell: "C7", value: pharmacy ? 0 : 120 }, { sheet: DAY, cell: "C9", value: pharmacy ? -300 : 0 }, { sheet: DAY, cell: `C${DAY_NET}`, value: pharmacy ? -305 : 115 },
        ...only(pharmacy, () => [{ sheet: DAY, cell: `C${DAY_NET + 7}`, value: 120 }]),
      ],
    },
    {
      name: "a delivery that came later doesn't hide a sale of stock that wasn't there",
      set: [
        ...P.type(6, { name: "Chain", price: 30, ...base }),
        ...sales.type(18, { date: "2027-01-05", item: "Chain", by: "Unit", qty: 4, how: "Cash" }),
        ...sales.type(19, { date: "2027-02-03", item: "Chain", by: "Unit", qty: 6, how: "Cash" }),
        // Typed below a later sale, and still fine: 5 of February's 10 were left.
        ...sales.type(20, { date: "2027-02-02", item: "Rope", by: "Unit", qty: 1, how: "Cash" }),
        ...stock(12, "2027-02-01", "Chain", "Unit", 10, 200),
      ],
      expect: [{ ...sales.cell("fix", 18), value: "More than you had in stock" }, { ...sales.cell("fix", 19), value: "" }, { ...sales.cell("fix", 20), value: "" }],
    },
    ...only<ExcelCheck>(pharmacy, () => [{
      name: "a sale paid later counts as unpaid at the end of each month until then",
      set: [
        { ...setup.cell("today"), value: "2027-08-15" },
        ...sales.type(21, { date: "2027-05-05", item: "Rope", by: "Unit", qty: 2, how: NOT_PAID, laterOn: "2027-07-02", laterBy: "Cash" }),
        ...sales.type(22, { date: "2027-06-05", item: "Rope", by: "Unit", qty: 1, how: NOT_PAID }),
      ],
      // The 4 of 5 July were paid on the 10th, so they are never here.
      expect: [[3, 0], [4, 60], [5, 90], [6, 30], [7, 30], [8, 0]].map(([m, value]) => ({ ...pl.cell("later", m), value })),
    }]),
    {
      name: "a cost category typed twice on Setup is counted once",
      set: [{ sheet: "Setup", cell: `F${setup.groupRows("running").at(-1)}`, value: "Rent" }],
      expect: [{ ...pl.cell("running", 6), value: 75 }],
    },
  ];

  return {
    slug: k.slug,
    preview: pharmacy ? ["Products", "Expiring", "Sales", "Profit and loss", "Suppliers"] : ["Products", "Sales", "Customers", "Profit and loss", DAY],
    checks,
    demoChecks,

    async build({ demo, version }) {
      const wb = newWorkbook();
      await startSheet(wb, {
        title: k.title,
        what: k.what,
        steps: [
          "On the Setup sheet, type your business name and the first month of your year.",
          `On the Products sheet, list what you sell and its price${pharmacy ? ", and who may buy it" : ""}. If you buy in packs and sell in pieces, type how many units are in a pack.`,
          `On the Stock in sheet, add the stock you have today, dated the first day of your year, with "${HAD_IT}" under Paid by. Then add each delivery as it comes.`,
          `On the Sales sheet, add each sale, or one line a day for each product. The price fills in by itself unless you type another.`,
          "When a price or a pack size changes, add a line on Price changes with the day it starts. Don't type over the first one on Products, or your past sales change too.",
          pharmacy ? "Open Expiring every week. Record what you throw away on the Sales sheet as Expired." : "When a customer pays a debt, add it to Debts paid. Use the reminder text on the Customers sheet for the others.",
          "Use Day end to check the till every evening, and Profit and loss at the end of the month.",
        ],
        sheets: [
          ["Setup", "Your business and cost categories."],
          ["Products", `Prices, stock left, and what to order. Room for ${products.rows} products.`],
          ["Price changes", "New prices and pack sizes, and the day each one starts."],
          ["Stock in", `Every delivery. Room for ${count(stockIn.rows)} lines.`],
          ["Sales", `Every sale, and stock that was lost or used. Room for ${count(sales.rows)} lines.`],
          ...(pharmacy ? [["Expiring", "Batches that have expired or soon will, earliest first."] as [string, string]] : []),
          [people.sheet, pharmacy ? "What you owe each supplier, and what is overdue." : "What each customer owes you, with a reminder to send."],
          [peoplePaid.sheet, pharmacy ? "Payments to suppliers." : "Payments from credit customers."],
          ["Expenses", "Rent, wages and other costs. Not stock."],
          [DAY, "What should be in the till on any day."],
          [pl.sheet, "Sales, cost of stock, running costs and profit for each month."],
        ],
        notes: [
          "Stock is costed oldest first, so a new price from a supplier doesn't change the profit of past months.",
          "If a stock count finds less than the sheet says, add a line on Sales with the reason it left. If it finds more, add a line on Stock in with a cost of 0.",
          ...k.notes,
          `When something marked "${NOT_PAID}" is paid, leave that as it is and fill in "If paid later" beside it. Day end then counts the money on the day it moved.`,
          "Amounts include VAT. The pack is made for a business that is not registered for VAT; if you are, ask your accountant how to take VAT out of the profit.",
        ],
        version,
        paid: true,
      });

      await setup.draw(wb, demo);
      const data = (rows: Line[]) => (demo ? rows : undefined);
      const pr = products.draw(wb, { title: "Products", hint: "List each product once. The white columns fill in from Stock in and Sales.", data: data(d.products), freezeCol: 2 });
      say(pr, "B3", `"Stock at cost: KES "&TEXT(SUM(${products.all("value")}),"#,##0")&".  Products to order: "&SUMPRODUCT(--(LEN(${products.all("order")})>0))&"."`, { bold: true, color: COLOR.brand });
      await protect(pr);
      await protect(changes.draw(wb, { title: "Price changes", hint: "One line each time a price or a pack size changes. Leave the boxes that stay the same empty.", data: data(d.changes) }));
      await protect(stockIn.draw(wb, { title: "Stock in", hint: `One line for each product in a delivery. Stock you had before you began: pick "${HAD_IT}".`, data: data(d.stockIn) }));
      await protect(sales.draw(wb, { title: "Sales and stock out", hint: "One line for each product sold, or lost. Keep the lines in date order.", data: data(d.sales) }));
      if (pharmacy) {
        await drawExpiring(wb, expiring, stockIn, today, setup.ref("alert"));
      }
      const pp = people.draw(wb, { title: people.sheet, hint: pharmacy ? "What you owe, from Stock in lines marked On credit." : "What they owe, from Sales lines marked On credit.", data: data(d.people), freezeCol: 2 });
      say(pp, "B3", `"${pharmacy ? "You owe" : "Customers owe you"} KES "&TEXT(SUM(${people.all("owes")}),"#,##0")&".  ${pharmacy ? "Overdue" : "Older than 30 days"}: KES "&TEXT(SUM(${people.all("late")}),"#,##0")&"."`, { bold: true, color: COLOR.brand });
      await protect(pp);
      await protect(peoplePaid.draw(wb, { title: peoplePaid.sheet, hint: pharmacy ? "One line for each payment to a supplier." : "One line each time a credit customer pays.", data: data(d.peoplePaid) }));
      await protect(expenses.draw(wb, { title: "Expenses", hint: `${EXPENSES_HINT} Stock goes on Stock in, not here.`, data: data(d.expenses) }));

      const de = addSheet(wb, DAY, { widths: [3, 34, 18, 16, 16, 16, 3] });
      banner(de, "Day end", "Pick a day to see what came in and what should be in the till.", 7);
      text(de, "B4", "Day", { bold: true });
      input(de, "C4", null, FORMAT.date).value = (demo ? day(2027, 2, 12) : { formula: today }) as never;
      onlyDates(de, "C4");
      headers(de, 6, 2, ["", ...methods]);
      dayLines.forEach(([label, sign, f], i) => {
        const r = 7 + i;
        text(de, `B${r}`, label);
        methods.forEach((_, c) => { const col = "CDEF"[c]; calc(de, `${col}${r}`, sign === 1 ? f(col) : `-(${f(col)})`); });
      });
      text(de, `B${DAY_NET}`, "In less out", { bold: true });
      for (const col of "CDEF") calc(de, `${col}${DAY_NET}`, `SUM(${col}7:${col}${DAY_NET - 1})`, FORMAT.money, { bold: true, soft: true });
      const till: [string, string | null][] = [["Cash in the till when you opened", null], ["Cash that should be there now", `C${DAY_NET + 2}+C${DAY_NET}`], ["Cash you counted", null], ["Over (short is red)", `IF(C${DAY_NET + 4}="",0,C${DAY_NET + 4}-C${DAY_NET + 3})`]];
      till.forEach(([label, f], i) => {
        const r = DAY_NET + 2 + i;
        text(de, `B${r}`, label, { bold: f !== null });
        if (f) calc(de, `C${r}`, f, FORMAT.money, { bold: true, soft: true });
        else input(de, `C${r}`, demo ? [5_000, 0, 0][i] || null : null, FORMAT.money);
      });
      onlyAmounts(de, `C${DAY_NET + 2}`);
      onlyAmounts(de, `C${DAY_NET + 4}`);
      text(de, `B${DAY_NET + 7}`, `${pharmacy ? "Not paid yet" : "Sold on credit"} that day`);
      calc(de, `C${DAY_NET + 7}`, `SUMIFS(${sales.all("amount")},${sales.all("date")},$C$4,${sales.all("how")},"${saleLater}")`);
      say(de, `B${DAY_NET + 9}`, `"The two yellow till amounts are for the day you are checking. Change them each evening."`);
      await protect(de);

      await protect(await pl.draw(wb, { title: "Profit and loss", hint: "Worked out from the other sheets. Nothing to type here.", start: setup.ref("start"), tables }));
      await licenceSheet(wb, true);
      return wb;
    },
  };
}

const jan = (n: number) => day(2027, 1, n);
const feb = (n: number) => day(2027, 2, n);

export const retailPack = shop({
  slug: "retail-shop-pack",
  title: "Shop and hardware pack",
  what: "Stock, sales, credit customers and profit for a shop, in one file.",
  pharmacy: false,
  losses: ["Damaged or lost", "Used in the shop"],
  notes: ["Selling a loose piece from a pack is a sale by Unit. Selling the whole pack is a sale by Pack, at the pack price."],
  demo: {
    business: "Baraka Hardware and General Store",
    today: feb(28),
    products: [
      { name: "Cement, 50 kg bag", unit: "bag", price: 780, reorder: 40 },
      { name: "Nails, 3 inch", unit: "kg", per: 25, price: 190, packPrice: 4_400, reorder: 20 },
      { name: "Iron sheet, 30 gauge, 3 m", unit: "piece", price: 1_150, reorder: 15 },
      { name: "Paint, white, 4 litres", unit: "tin", per: 4, price: 1_650, packPrice: 6_300, reorder: 6 },
      { name: "Maize flour, 2 kg", unit: "packet", per: 12, price: 165, packPrice: 1_900, reorder: 24 },
      { name: "Soda, 500 ml", unit: "bottle", per: 24, price: 60, packPrice: 1_300, reorder: 24 },
      { name: "Padlock, medium", unit: "piece", price: 450, reorder: 5 },
    ],
    changes: [
      { date: feb(3), item: "Cement, 50 kg bag", price: 800 },
      { date: feb(8), item: "Paint, white, 4 litres", price: 1_700, packPrice: 6_500 },
    ],
    stockIn: [
      { date: jan(1), supplier: "Stock count", item: "Cement, 50 kg bag", by: "Unit", qty: 60, cost: 39_600, paid: HAD_IT },
      { date: jan(1), supplier: "Stock count", item: "Nails, 3 inch", by: "Unit", qty: 40, cost: 5_800, paid: HAD_IT },
      { date: jan(1), supplier: "Stock count", item: "Padlock, medium", by: "Unit", qty: 12, cost: 3_360, paid: HAD_IT },
      { date: jan(5), supplier: "Thika Steel Mills", item: "Iron sheet, 30 gauge, 3 m", by: "Unit", qty: 50, cost: 46_000, etims: "0040031001", paid: "Bank" },
      { date: jan(6), supplier: "Coast Paints", item: "Paint, white, 4 litres", by: "Pack", qty: 5, cost: 25_600, etims: "0040031044", paid: "M-Pesa" },
      { date: jan(8), supplier: "Ruiru Millers", item: "Maize flour, 2 kg", by: "Pack", qty: 10, cost: 16_800, etims: "0040031090", paid: "Cash" },
      { date: jan(8), supplier: "Depot, Ruiru", item: "Soda, 500 ml", by: "Pack", qty: 6, cost: 6_480, paid: "Cash" },
      { date: feb(2), supplier: "Bamba Distributors", item: "Cement, 50 kg bag", by: "Unit", qty: 100, cost: 69_000, etims: "0040031873", paid: NOT_PAID, laterOn: feb(26), laterBy: "Bank" },
    ],
    sales: [
      { date: jan(7), item: "Cement, 50 kg bag", by: "Unit", qty: 25, how: "M-Pesa" },
      { date: jan(9), item: "Nails, 3 inch", by: "Unit", qty: 6.5, how: "Cash" },
      { date: jan(11), item: "Iron sheet, 30 gauge, 3 m", by: "Unit", qty: 20, price: 1_100, how: CREDIT, ref: "Mwangi Builders" },
      { date: jan(14), item: "Maize flour, 2 kg", by: "Unit", qty: 30, how: "Cash" },
      { date: jan(14), item: "Maize flour, 2 kg", by: "Pack", qty: 3, how: "M-Pesa" },
      { date: jan(20), item: "Soda, 500 ml", by: "Unit", qty: 70, how: "Cash" },
      { date: jan(22), item: "Paint, white, 4 litres", by: "Unit", qty: 9, how: "Card" },
      { date: jan(25), item: "Maize flour, 2 kg", by: "Unit", qty: 4, how: "Damaged or lost" },
      { date: feb(4), item: "Cement, 50 kg bag", by: "Unit", qty: 60, how: CREDIT, ref: "Mwangi Builders" },
      { date: feb(9), item: "Paint, white, 4 litres", by: "Pack", qty: 2, how: "Bank" },
      { date: feb(10), item: "Nails, 3 inch", by: "Pack", qty: 1, how: CREDIT, ref: "Grace, Section 9" },
      { date: feb(12), item: "Padlock, medium", by: "Unit", qty: 8, how: "Cash" },
      { date: feb(12), item: "Iron sheet, 30 gauge, 3 m", by: "Unit", qty: 12, how: "M-Pesa" },
      { date: feb(12), item: "Paint, white, 4 litres", by: "Unit", qty: 1, how: "Used in the shop" },
    ],
    people: [
      { name: "Mwangi Builders", phone: "0700000001", limit: 60_000, open: 8_500 },
      { name: "Grace, Section 9", phone: "0700000002", limit: 5_000 },
      { name: "St Mary's School", phone: "0700000003", limit: 40_000, open: 12_000 },
    ],
    peoplePaid: [
      { date: jan(30), who: "Mwangi Builders", amount: 20_000, paid: "M-Pesa", ref: "TAU1EXAMPL" },
      { date: feb(12), who: "St Mary's School", amount: 12_000, paid: "Bank" },
    ],
    expenses: [
      { date: jan(5), to: "Landlord", what: "January rent", cat: "Rent", etims: "0040020011", amount: 18_000, paid: "Bank" },
      { date: jan(31), to: "Shop assistant", what: "January wages", cat: "Salaries and wages", amount: 15_000, paid: "M-Pesa" },
      { date: feb(5), to: "Landlord", what: "February rent", cat: "Rent", etims: "0040020042", amount: 18_000, paid: "Bank" },
      { date: feb(12), to: "Boda rider", what: "Deliveries", cat: "Transport and fuel", amount: 700, paid: "Cash" },
      { date: feb(27), to: "Shop assistant", what: "February wages", cat: "Salaries and wages", amount: 15_000, paid: "M-Pesa" },
      { date: feb(28), to: "Owner", what: "Family", cat: "Owner took money out", amount: 10_000, paid: "M-Pesa" },
    ],
  },
});

export const pharmacyPack = shop({
  slug: "pharmacy-pack",
  title: "Pharmacy and chemist pack",
  what: "Stock by batch and expiry, sales, suppliers' credit and profit, in one file.",
  pharmacy: true,
  losses: ["Expired", "Damaged or lost"],
  notes: [
    "This file doesn't replace your prescription book, poisons book or controlled drugs register. Keep those as the law asks.",
    "Write a prescription number, never the patient's name, and put a password on the file: File > Info > Protect Workbook > Encrypt with Password.",
  ],
  demo: {
    business: "Baraka Chemist",
    today: feb(28),
    products: [
      { name: "Paracetamol 500 mg", legal: "General sale", unit: "tablet", per: 100, price: 3, packPrice: 250, reorder: 300 },
      { name: "Amoxicillin 500 mg", legal: PRESCRIPTION, unit: "capsule", per: 100, price: 12, packPrice: 1_100, reorder: 200 },
      { name: "Cough syrup, 100 ml", legal: "Pharmacy only", unit: "bottle", per: 12, price: 280, reorder: 10 },
      { name: "Oral rehydration salts", legal: "General sale", unit: "sachet", per: 50, price: 25, packPrice: 1_100, reorder: 60 },
      { name: "Salbutamol inhaler", legal: PRESCRIPTION, unit: "piece", price: 420, reorder: 6 },
      { name: "Cetirizine 10 mg", legal: "Pharmacy only", unit: "tablet", per: 100, price: 8, reorder: 100 },
    ],
    changes: [{ date: feb(10), item: "Amoxicillin 500 mg", price: 13, packPrice: 1_200 }],
    stockIn: [
      { date: jan(1), item: "Paracetamol 500 mg", batch: "PC2201", expiry: day(2027, 4, 30), by: "Pack", qty: 8, cost: 1_040, paid: HAD_IT },
      { date: jan(1), item: "Cough syrup, 100 ml", batch: "CS118", expiry: day(2027, 2, 15), by: "Unit", qty: 18, cost: 2_880, paid: HAD_IT },
      { date: jan(4), supplier: "Example Pharma Ltd", item: "Amoxicillin 500 mg", batch: "AX904", expiry: day(2028, 6, 30), by: "Pack", qty: 10, cost: 6_200, etims: "0040051201", paid: CREDIT },
      { date: jan(4), supplier: "Example Pharma Ltd", item: "Paracetamol 500 mg", batch: "PC2307", expiry: day(2028, 9, 30), by: "Pack", qty: 10, cost: 1_400, etims: "0040051201", paid: CREDIT },
      { date: jan(12), supplier: "Mlima Medical Supplies", item: "Oral rehydration salts", batch: "OR55", expiry: day(2028, 1, 31), by: "Pack", qty: 4, cost: 2_600, etims: "0040051377", paid: "M-Pesa" },
      { date: jan(12), supplier: "Mlima Medical Supplies", item: "Salbutamol inhaler", batch: "SB07", expiry: day(2027, 5, 31), by: "Unit", qty: 15, cost: 3_900, etims: "0040051377", paid: "M-Pesa" },
      { date: feb(3), supplier: "Example Pharma Ltd", item: "Cough syrup, 100 ml", batch: "CS131", expiry: day(2028, 8, 31), by: "Pack", qty: 3, cost: 6_120, etims: "0040051902", paid: CREDIT },
      { date: feb(3), supplier: "Example Pharma Ltd", item: "Cetirizine 10 mg", batch: "CT66", expiry: day(2028, 3, 31), by: "Pack", qty: 4, cost: 1_000, etims: "0040051902", paid: CREDIT },
    ],
    sales: [
      { date: jan(6), item: "Paracetamol 500 mg", by: "Unit", qty: 340, how: "Cash" },
      { date: jan(9), item: "Amoxicillin 500 mg", by: "Unit", qty: 210, how: "M-Pesa", ref: "RX-0101 to 0110" },
      { date: jan(15), item: "Cough syrup, 100 ml", by: "Unit", qty: 11, how: "M-Pesa" },
      { date: jan(21), item: "Salbutamol inhaler", by: "Unit", qty: 5, how: "Cash", ref: "RX-0119" },
      { date: jan(28), item: "Oral rehydration salts", by: "Unit", qty: 95, how: "Cash" },
      { date: feb(6), item: "Paracetamol 500 mg", by: "Pack", qty: 6, how: "M-Pesa" },
      { date: feb(12), item: "Amoxicillin 500 mg", by: "Unit", qty: 300, how: "Card", ref: "RX-0131 to 0144" },
      { date: feb(12), item: "Cetirizine 10 mg", by: "Unit", qty: 60, how: "Cash" },
      { date: feb(14), item: "Salbutamol inhaler", by: "Unit", qty: 6, how: NOT_PAID, ref: "RX-0150" },
      { date: feb(16), item: "Cough syrup, 100 ml", by: "Unit", qty: 4, how: "Expired" },
    ],
    people: [
      { name: "Example Pharma Ltd", phone: "0700000011", days: 30, open: 4_500 },
      { name: "Mlima Medical Supplies", phone: "0700000012", days: 14 },
    ],
    peoplePaid: [{ date: feb(5), who: "Example Pharma Ltd", amount: 8_000, paid: "Bank", ref: "FT27036" }],
    expenses: [
      { date: jan(5), to: "Landlord", what: "January rent", cat: "Rent", etims: "0040020011", amount: 2_200, paid: "M-Pesa" },
      { date: feb(5), to: "Landlord", what: "February rent", cat: "Rent", etims: "0040020042", amount: 2_200, paid: "M-Pesa" },
      { date: feb(12), to: "KPLC", what: "Tokens", cat: "Electricity and water", amount: 500, paid: "Cash" },
    ],
  },
});
