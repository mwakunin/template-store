// Cafe and restaurant pack: recipe costs, daily takings, stock counts, a staff
// rota and monthly profit.
//
// Food cost in the profit comes from what was bought and counted, never from
// recipes. The recipes give the figure to compare it with, and the gap is
// waste, big portions or theft.
import {
  arrivalCols, asOf, categoryLines, changeNote, changesTable, costGroups, dateRules, EXPENSES_HINT, expensesTable, fixCol, inMonth, NOT_PAID,
  notIn, quoted, Report, say, Setup, startField, Table, todayField, workingCol, type Col, type Line,
} from "./blocks";
import {
  calc, COLOR, day, FORMAT, input, licenceSheet, newWorkbook, onlyDates, protect, startSheet, text, type ExcelCheck, type Template,
} from "./kit";

const SHIFTS = 8;

const setup = new Setup(
  [
    { key: "name", label: "Business name", demo: "Baraka Cafe" },
    startField(),
    todayField(day(2027, 2, 28)),
    { key: "target", label: "Food cost you aim for, out of the price", value: 0.35, format: "0%", kind: "amount" },
    { key: "stock", label: "Stock you had at the start, at cost (KES)", demo: 14_000, format: FORMAT.money, kind: "amount" },
  ],
  costGroups([
    "Rent", "Salaries and wages", "Casual workers", "NSSF and Housing Levy, employer", "Gas and charcoal", "Electricity and water", "Packaging", "Delivery app commission",
    "Cleaning", "Transport and fuel", "Repairs", "Licences and permits", "Advertising", "M-Pesa and bank charges", "Loan interest", "Other running costs",
  ]),
  [{ key: "shifts", label: "Shift", rows: SHIFTS, names: ["Morning", "Evening", "Full day", "Half day"], extra: { label: "Hours", values: [8, 8, 11, 5] } }],
  [
    "Type the first month as its first day, like 1/1/2027.",
    "35% means a dish sold at KES 100 has KES 35 of food in it. Pick what suits your kitchen.",
  ],
);

const ingredients: Table = new Table("Ingredients", 150, [
  { key: "name", label: "Ingredient", width: 28, kind: "text" },
  { key: "buy", label: "Bought by the", width: 13, kind: "text" },
  { key: "price", label: "Market price today", width: 13, kind: "money" },
  { key: "use", label: "Used in", width: 11, kind: "text" },
  { key: "per", label: "How many in one", width: 12, kind: "count" },
  { key: "good", label: "Part you can use (empty means all)", width: 15, kind: "count", format: "0%" },
  { key: "each", label: "Cost of one g, ml or piece", width: 14, kind: "calc", format: "#,##0.000;-#,##0.000;", bold: true, f: (r) => `IF(OR(${ingredients.at("name", r)}="",N(${ingredients.at("per", r)})=0),0,${ingredients.at("price", r)}/${ingredients.at("per", r)}/IF(N(${ingredients.at("good", r)})=0,1,${ingredients.at("good", r)}))` },
  { key: "paid", label: "Average price you paid", width: 14, kind: "calc", f: (r) => `IF(${ingredients.at("name", r)}="",0,IF(SUMIFS(${bought.all("qty")},${bought.all("item")},${ingredients.at("name", r)})=0,0,SUMIFS(${bought.all("cost")},${bought.all("item")},${ingredients.at("name", r)})/SUMIFS(${bought.all("qty")},${bought.all("item")},${ingredients.at("name", r)})))` },
  { key: "note", label: "Watch", width: 24, kind: "calc", format: "@", warn: true, f: (r) => `IF(OR(${ingredients.at("paid", r)}=0,N(${ingredients.at("price", r)})=0),"",IF(${ingredients.at("paid", r)}>${ingredients.at("price", r)}*1.1,"You pay over this price",IF(${ingredients.at("paid", r)}<${ingredients.at("price", r)}*0.9,"The price has gone up","")))` },
  fixCol(() => ingredients, (r) => [
    [`${ingredients.at("name", r)}=""`, "Add the name"],
    [`COUNTIF(${ingredients.all("name")},${ingredients.at("name", r)})>1`, "This is listed twice"],
    [`${ingredients.at("price", r)}=""`, "Add the price"],
    [`N(${ingredients.at("per", r)})=0`, "Add how many in one"],
    [`N(${ingredients.at("good", r)})>1`, "The part you can use is over 100%"],
  ], 32),
]);

const menu: Table = new Table("Menu", 80, [
  { key: "dish", label: "Dish or drink", width: 28, kind: "text" },
  { key: "makes", label: "Portions its recipe makes", width: 13, kind: "count" },
  { key: "price", label: "First price", width: 12, kind: "money", note: changeNote },
  { key: "now", label: "Price today", width: 12, kind: "calc", f: (r) => `IF(${menu.at("dish", r)}="",0,${asOf(changes, "price", menu.at("dish", r), setup.ref("today"), `N(${menu.at("price", r)})`)})` },
  { key: "pack", label: "Packaging for one", width: 12, kind: "money" },
  { key: "cost", label: "Food cost of one", width: 13, kind: "calc", bold: true, f: (r) => `IF(OR(${menu.at("dish", r)}="",N(${menu.at("makes", r)})=0),0,ROUND(SUMIFS(${recipes.all("cost")},${recipes.all("dish")},${menu.at("dish", r)})/${menu.at("makes", r)}+${menu.at("pack", r)},2))` },
  { key: "share", label: "Food cost out of the price", width: 13, kind: "calc", format: "0.0%;-0.0%;", f: (r) => `IF(${menu.at("now", r)}=0,0,${menu.at("cost", r)}/${menu.at("now", r)})` },
  { key: "profit", label: "Left from each one", width: 13, kind: "calc", f: (r) => `IF(${menu.at("cost", r)}=0,0,${menu.at("now", r)}-${menu.at("cost", r)})` },
  { key: "raise", label: "Price that meets your aim", width: 14, kind: "calc", f: (r) => `IF(OR(${menu.at("cost", r)}=0,${setup.ref("target")}=0),0,IF(${menu.at("share", r)}<=${setup.ref("target")},0,ROUNDUP(${menu.at("cost", r)}/${setup.ref("target")}/10,0)*10))` },
  { key: "sold", label: "Sold this year", width: 11, kind: "calc", format: FORMAT.count, f: (r) => `IF(${menu.at("dish", r)}="",0,SUMIFS(${sold.all("qty")},${sold.all("dish")},${menu.at("dish", r)}))` },
  { key: "made", label: "Left from all of them", width: 14, kind: "calc", f: (r) => `IF(${menu.at("dish", r)}="",0,SUMIFS(${sold.all("amount")},${sold.all("dish")},${menu.at("dish", r)})-${menu.at("sold", r)}*${menu.at("cost", r)})` },
  fixCol(() => menu, (r) => [
    [`${menu.at("dish", r)}=""`, "Add the dish"],
    [`COUNTIF(${menu.all("dish")},${menu.at("dish", r)})>1`, "This is listed twice"],
    [`N(${menu.at("makes", r)})=0`, "Add the portions it makes"],
    [`N(${menu.at("price", r)})=0`, "Add the price"],
    [`${menu.at("cost", r)}=${menu.at("pack", r)}+0`, "Add its recipe on Recipes"],
  ], 28),
]);

const changes = changesTable(setup, {
  label: "Dish or drink", list: () => menu.all("dish"), from: "Menu", values: [{ key: "price", label: "New price", kind: "money" }],
});

const recipes: Table = new Table("Recipes", 800, [
  { key: "dish", label: "Dish or drink", width: 28, kind: "pick", list: menu.all("dish"), help: "Add the dish on the Menu sheet first." },
  { key: "item", label: "Ingredient", width: 28, kind: "pick", list: ingredients.all("name"), help: "Add it on the Ingredients sheet first." },
  { key: "qty", label: "How much", width: 12, kind: "count" },
  { key: "unit", label: "In", width: 10, kind: "calc", format: "@", f: (r) => `IF(${recipes.at("item", r)}="","",${ingredients.find(recipes.at("item", r), "name", "use", '""')}&"")` },
  { key: "cost", label: "Cost (KES)", width: 13, kind: "calc", bold: true, f: (r) => `IF(OR(${recipes.at("item", r)}="",${recipes.at("qty", r)}=""),0,${recipes.at("qty", r)}*${ingredients.find(recipes.at("item", r), "name", "each")})` },
  fixCol(() => recipes, (r) => [
    [notIn(menu.all("dish"), recipes.at("dish", r)), "Pick a dish from the Menu"],
    [notIn(ingredients.all("name"), recipes.at("item", r)), "Pick from Ingredients"],
    [`${recipes.at("qty", r)}=""`, "Add how much"],
  ]),
]);

const sold: Table = new Table("Dishes sold", 3_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "dish", label: "Dish or drink", width: 28, kind: "pick", list: menu.all("dish"), help: "Add the dish on the Menu sheet first." },
  { key: "qty", label: "How many", width: 11, kind: "count" },
  { key: "price", label: "Price, only if different", width: 14, kind: "money" },
  { key: "amount", label: "Amount (KES)", width: 14, kind: "calc", bold: true, f: (r) => `IF(OR(${sold.at("dish", r)}="",${sold.at("qty", r)}=""),0,ROUND(${sold.at("qty", r)}*IF(${sold.at("price", r)}<>"",${sold.at("price", r)},${asOf(changes, "price", sold.at("dish", r), sold.at("date", r), menu.find(sold.at("dish", r), "dish", "price"))}),2))` },
  { key: "cost", label: "Food cost, at today's prices", width: 15, kind: "calc", f: (r) => `IF(OR(${sold.at("dish", r)}="",${sold.at("qty", r)}=""),0,${sold.at("qty", r)}*${menu.find(sold.at("dish", r), "dish", "cost")})` },
  fixCol(() => sold, (r) => [
    ...dateRules(setup, sold, r),
    [notIn(menu.all("dish"), sold.at("dish", r)), "Pick a dish from the Menu"],
    [`${sold.at("qty", r)}=""`, "Add how many"],
  ]),
]);

const WAYS = [["cash", "Cash"], ["mpesa", "M-Pesa"], ["card", "Card"], ["apps", "Delivery apps, before commission"]] as const;
const takings: Table = new Table("Takings", 400, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  ...WAYS.map(([key, label]): Col => ({ key, label, width: 15, kind: "money" })),
  { key: "total", label: "Total taken", width: 15, kind: "calc", bold: true, f: (r) => `SUM(${takings.at("cash", r)}:${takings.at("apps", r)})` },
  { key: "dishes", label: "Dishes sold add up to", width: 15, kind: "calc", f: (r) => `IF(${takings.at("date", r)}="",0,SUMIFS(${sold.all("amount")},${sold.all("date")},${takings.at("date", r)}))` },
  { key: "diff", label: "Over (short is red)", width: 15, kind: "calc", f: (r) => `IF(${takings.at("dishes", r)}=0,0,${takings.at("total", r)}-${takings.at("dishes", r)})` },
  fixCol(() => takings, (r) => [
    ...dateRules(setup, takings, r),
    [`COUNTIF(${takings.all("date")},${takings.at("date", r)})>1`, "This day is listed twice"],
    [`${takings.at("total", r)}=0`, "Add what you took"],
  ]),
]);

const bought: Table = new Table("Stock bought", 1_500, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "from", label: "Bought from", width: 26, kind: "text" },
  { key: "item", label: "Ingredient", width: 28, kind: "pick", list: ingredients.all("name"), help: "Add it on the Ingredients sheet first." },
  { key: "qty", label: "How many", width: 11, kind: "count" },
  { key: "unit", label: "Of", width: 10, kind: "calc", format: "@", f: (r) => `IF(${bought.at("item", r)}="","",${ingredients.find(bought.at("item", r), "name", "buy", '""')}&"")` },
  { key: "cost", label: "Cost of all (KES)", width: 14, kind: "money" },
  { key: "etims", label: "eTIMS invoice no.", width: 17, kind: "code" },
  { key: "paid", label: "Paid by", width: 14, kind: "pick", list: quoted(["Cash", "M-Pesa", "Bank", NOT_PAID]) },
  fixCol(() => bought, (r) => [
    ...dateRules(setup, bought, r),
    [notIn(ingredients.all("name"), bought.at("item", r)), "Pick from Ingredients"],
    [`${bought.at("qty", r)}=""`, "Add how many"],
    [`${bought.at("cost", r)}=""`, "Add the cost"],
    [`${bought.at("paid", r)}=""`, "Pick how it was paid"],
  ]),
  workingCol("units", (r) => `N(${bought.at("qty", r)})`),
  workingCol("each", (r) => `IF(${bought.at("units", r)}=0,0,N(${bought.at("cost", r)})/${bought.at("units", r)})`),
  ...arrivalCols(() => bought),
]);

// Counted at the end of each month. The oldest stock is used first, so what is
// left came from the newest purchases up to then. Anything beyond those was there
// from the start and keeps its first cost, never today's market price: that
// would change months already finished.
const monthEnd = (m: number) => `EDATE(${setup.ref("start")},${m + 1})`;
const leftOver = (r: number, m: number) => {
  const [item, when, before, units, each] = ["item", "when", "before", "units", "each"].map((k) => bought.all(k));
  const [count, came] = [counts.at(`c${m}`, r), counts.at(`t${m}`, r)];
  // The units used so far. A purchase is left if it reaches past them.
  const used = `(${came}-${count})`;
  return `SUMPRODUCT((${item}=${counts.at("name", r)})*(${when}<${monthEnd(m)})*(${before}+${units}>${used})*${each}*((${before}>=${used})*${units}+(${before}<${used})*(${before}+${units}-${used})))+MAX(0,${count}-${came})*${counts.at("first", r)}`;
};
const counts: Table = new Table("Stock count", ingredients.rows, [
  { key: "name", label: "Ingredient", width: 26, kind: "calc", format: "@", f: (r) => `Ingredients!${ingredients.at("name", r)}&""` },
  { key: "unit", label: "Count in", width: 11, kind: "calc", format: "@", f: (r) => `Ingredients!${ingredients.at("buy", r)}&""` },
  { key: "first", label: "Cost of one when you began", width: 13, kind: "money" },
  ...Array.from({ length: 12 }, (_, m): Col => ({ key: `c${m}`, label: "", width: 10, kind: "count" })),
  ...Array.from({ length: 12 }, (_, m): Col => ({
    key: `w${m}`, label: "", width: 11, kind: "calc",
    f: (r) => `IF(OR(${counts.at("name", r)}="",${counts.at(`c${m}`, r)}=""),0,ROUND(${leftOver(r, m)},2))`,
  })),
  fixCol(() => counts, (r) => [
    [`${counts.at("name", r)}=""`, "No ingredient on this line"],
    [`AND(${counts.at("first", r)}="",SUMPRODUCT(--(${counts.at("c0", r)}:${counts.at("c11", r)}>${counts.at("t0", r)}:${counts.at("t11", r)}))>0)`, "Add the cost of one when you began"],
  ], 34),
  // Bought up to the end of each month.
  ...Array.from({ length: 12 }, (_, m) => workingCol(`t${m}`, (r) => `IF(${counts.at("name", r)}="",0,SUMIFS(${bought.all("units")},${bought.all("item")},${counts.at("name", r)},${bought.all("when")},"<"&${monthEnd(m)}))`)),
]);

const expenses = expensesTable(setup);

const no = (m: string) => m.charCodeAt(0) - 67; // column C is month 0
const before = (m: string) => String.fromCharCode(m.charCodeAt(0) - 1);
const pl: Report = new Report("Profit and loss", [
  { heading: "Sales" },
  ...WAYS.map(([key, label]) => ({ key, label: label.split(",")[0], f: (m: string) => `SUMIFS(${takings.all(key)},${inMonth(takings, m)})` })),
  { key: "sales", label: "Total sales", strong: true, f: (m) => pl.sum("cash", "apps", m) },
  { heading: "Food and drink used" },
  { key: "open", label: "Stock at the start", f: (m) => (m === "C" ? `${setup.ref("stock")}+0` : pl.ref("close", before(m))), year: () => pl.ref("open", "C") },
  { key: "bought", label: "Stock bought", f: (m) => `SUMIFS(${bought.all("cost")},${inMonth(bought, m)})` },
  // No count yet: take the stock as unchanged, and say so below.
  { key: "close", label: "Less stock at the end", f: (m) => `IF(COUNT(${counts.all(`c${no(m)}`)})=0,${pl.ref("open", m)},SUM(${counts.all(`w${no(m)}`)}))`, year: () => pl.ref("close", "N") },
  { key: "used", label: "Food and drink used", strong: true, f: (m) => `${pl.ref("open", m)}+${pl.ref("bought", m)}-${pl.ref("close", m)}`, year: "sum" },
  { key: "share", label: "Food cost out of every KES 100 sold", f: (m) => `IF(${pl.ref("sales", m)}=0,0,${pl.ref("used", m)}/${pl.ref("sales", m)}*100)`, year: (c) => `IF(${pl.ref("sales", c)}=0,0,${pl.ref("used", c)}/${pl.ref("sales", c)}*100)` },
  { key: "gross", label: "Gross profit", strong: true, f: (m) => `${pl.ref("sales", m)}-${pl.ref("used", m)}` },
  { heading: "Running costs" },
  ...categoryLines(setup, "running", expenses),
  { key: "running", label: "Total running costs", strong: true, f: (m) => pl.sum("running0", "running17", m) },
  { key: "net", label: "Profit before tax", strong: true, f: (m) => `${pl.ref("gross", m)}-${pl.ref("running", m)}` },
  { heading: "Check the kitchen" },
  { key: "counted", label: "Stock counted at the end of the month?", format: "@", year: "none", f: (m) => `IF(COUNT(${counts.all(`c${no(m)}`)})=0,"No","Yes")` },
  { key: "recipe", label: "What the recipes say you should have used", f: (m) => `SUMIFS(${sold.all("cost")},${inMonth(sold, m)})` },
  { key: "gap", label: "Used more than the recipes say", f: (m) => `IF(${pl.ref("counted", m)}="No",0,${pl.ref("used", m)}-${pl.ref("recipe", m)})` },
  { heading: "Not in the profit" },
  ...categoryLines(setup, "other", expenses),
]);

const ROTA = "Rota";
const DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
const week = (r: number) => `${rota.at("d0", r)}:${rota.at("d6", r)}`;
const rota: Table = new Table(ROTA, 25, [
  { key: "name", label: "Name", width: 24, kind: "text" },
  { key: "job", label: "Job", width: 16, kind: "text" },
  ...DAYS.map((label, i): Col => ({ key: `d${i}`, label, width: 11, kind: "pick", list: setup.list("shifts"), help: `Pick a shift from Setup, or leave it empty for a day off.` })),
  { key: "days", label: "Days", width: 8, kind: "calc", format: FORMAT.count, f: (r) => `COUNTA(${week(r)})` },
  { key: "hours", label: "Hours", width: 9, kind: "calc", format: FORMAT.count, bold: true, f: (r) => Array.from({ length: SHIFTS }, (_, i) => `IF(OR(${setup.listItem("shifts", i)}="",${setup.listRepeats("shifts", i)}),0,COUNTIF(${week(r)},${setup.listItem("shifts", i)}&"")*${setup.listItemExtra("shifts", i)})`).join("+") },
  { key: "rate", label: "Pay for a day", width: 12, kind: "money" },
  { key: "pay", label: "Pay for the week", width: 14, kind: "calc", bold: true, f: (r) => `${rota.at("days", r)}*${rota.at("rate", r)}` },
], 7);

// --- Demo and checks -----------------------------------------------------------------------------
const jan = (n: number) => day(2027, 1, n);
const feb = (n: number) => day(2027, 2, n);
const demo = {
  ingredients: [
    { name: "Wheat flour", buy: "kg", price: 85, use: "g", per: 1_000 },
    { name: "Cooking oil", buy: "litre", price: 310, use: "ml", per: 1_000 },
    { name: "Beef", buy: "kg", price: 680, use: "g", per: 1_000, good: 0.8 },
    { name: "Rice, pishori", buy: "kg", price: 210, use: "g", per: 1_000 },
    { name: "Milk", buy: "litre", price: 65, use: "ml", per: 1_000 },
    { name: "Tomatoes", buy: "kg", price: 120, use: "g", per: 1_000, good: 0.9 },
    { name: "Onions", buy: "kg", price: 110, use: "g", per: 1_000, good: 0.9 },
    { name: "Tea leaves", buy: "500 g packet", price: 240, use: "g", per: 500 },
    { name: "Sugar", buy: "kg", price: 150, use: "g", per: 1_000 },
  ] as Line[],
  menu: [
    { dish: "Chapati", makes: 10, price: 30 },
    { dish: "Beef stew with rice", makes: 5, price: 350, pack: 12 },
    { dish: "Milk tea", makes: 8, price: 50 },
  ] as Line[],
  changes: [{ date: feb(1), item: "Milk tea", price: 55 }] as Line[],
  recipes: [
    { dish: "Chapati", item: "Wheat flour", qty: 1_000 }, { dish: "Chapati", item: "Cooking oil", qty: 120 },
    { dish: "Beef stew with rice", item: "Beef", qty: 1_000 }, { dish: "Beef stew with rice", item: "Rice, pishori", qty: 600 },
    { dish: "Beef stew with rice", item: "Tomatoes", qty: 300 }, { dish: "Beef stew with rice", item: "Onions", qty: 200 }, { dish: "Beef stew with rice", item: "Cooking oil", qty: 60 },
    { dish: "Milk tea", item: "Milk", qty: 1_200 }, { dish: "Milk tea", item: "Tea leaves", qty: 20 }, { dish: "Milk tea", item: "Sugar", qty: 120 },
  ] as Line[],
  sold: [
    { date: jan(8), dish: "Chapati", qty: 120 }, { date: jan(8), dish: "Beef stew with rice", qty: 38 }, { date: jan(8), dish: "Milk tea", qty: 95 },
    { date: jan(9), dish: "Chapati", qty: 140 }, { date: jan(9), dish: "Beef stew with rice", qty: 45 }, { date: jan(9), dish: "Milk tea", qty: 110 },
    { date: feb(5), dish: "Chapati", qty: 150 }, { date: feb(5), dish: "Beef stew with rice", qty: 52 }, { date: feb(5), dish: "Milk tea", qty: 120 },
  ] as Line[],
  takings: [
    { date: jan(8), cash: 6_900, mpesa: 12_300, apps: 2_350 },
    { date: jan(9), cash: 7_250, mpesa: 14_650, card: 1_100, apps: 2_450 },
    { date: feb(5), cash: 8_200, mpesa: 18_500, apps: 2_600 },
  ] as Line[],
  bought: [
    { date: jan(7), from: "Marikiti market", item: "Beef", qty: 18, cost: 11_700, paid: "Cash" },
    { date: jan(7), from: "Ruiru Millers", item: "Wheat flour", qty: 24, cost: 1_920, etims: "0040081002", paid: "M-Pesa" },
    { date: jan(7), from: "Ruiru Millers", item: "Rice, pishori", qty: 25, cost: 5_000, etims: "0040081002", paid: "M-Pesa" },
    { date: jan(8), from: "Dairy", item: "Milk", qty: 32, cost: 1_920, paid: "Cash" },
    { date: feb(4), from: "Marikiti market", item: "Beef", qty: 12, cost: 8_160, paid: "Cash" },
    { date: feb(4), from: "Dairy", item: "Milk", qty: 20, cost: 1_300, paid: "Cash" },
  ] as Line[],
  counts: [{ first: 80, c0: 40, c1: 25 }, { first: 305, c0: 9, c1: 7 }, { c0: 4, c1: 5 }, { first: 200, c0: 22, c1: 15 }, {}, {}, {}, { first: 235, c0: 6, c1: 5 }, { first: 145, c0: 10, c1: 9 }] as Line[],
  expenses: [
    { date: jan(5), to: "Landlord", what: "January rent", cat: "Rent", etims: "0040020011", amount: 9_000, paid: "Bank" },
    { date: jan(31), to: "Gas supplier", what: "13 kg refill, 2", cat: "Gas and charcoal", amount: 6_400, paid: "M-Pesa" },
    { date: feb(5), to: "Landlord", what: "February rent", cat: "Rent", etims: "0040020042", amount: 9_000, paid: "Bank" },
  ] as Line[],
  rota: [
    { name: "Achieng", job: "Cook", d0: "Full day", d1: "Full day", d2: "Full day", d3: "Full day", d4: "Full day", rate: 1_200 },
    { name: "Brian", job: "Cook", d3: "Half day", d4: "Full day", d5: "Full day", d6: "Full day", rate: 1_100 },
    { name: "Chebet", job: "Waiter", d0: "Morning", d1: "Morning", d2: "Morning", d4: "Morning", d5: "Morning", rate: 800 },
    { name: "David", job: "Waiter", d1: "Evening", d2: "Evening", d3: "Evening", d5: "Evening", d6: "Evening", rate: 800 },
  ] as Line[],
};

const checks: ExcelCheck[] = [
  {
    name: "a dish's cost, with waste and packaging, and the price that meets the aim",
    set: [
      ...ingredients.type(1, { name: "Beef", buy: "kg", price: 800, use: "g", per: 1_000, good: 0.8 }),
      ...ingredients.type(2, { name: "Rice", buy: "kg", price: 200, use: "g", per: 1_000 }),
      ...menu.type(1, { dish: "Stew", makes: 4, price: 200, pack: 10 }),
      ...recipes.type(1, { dish: "Stew", item: "Beef", qty: 400 }),
      ...recipes.type(recipes.rows, { dish: "Stew", item: "Rice", qty: 400 }),
    ],
    expect: [
      // 400 g at KES 1.00 and 400 g at KES 0.20, over 4 portions, plus packaging.
      { ...ingredients.cell("each", 1), value: 1 }, { ...menu.cell("cost", 1), value: 130 }, { ...menu.cell("share", 1), value: 0.65 }, { ...menu.cell("raise", 1), value: 380 },
      { ...menu.cell("fix", 1), value: "" },
    ],
  },
  {
    name: "food cost comes from buying and counting, and the gap from the recipes",
    set: [
      { ...setup.cell("stock"), value: 1_000 },
      ...bought.type(1, { date: "2027-01-05", item: "Beef", qty: 10, cost: 7_000, paid: "Cash" }),
      ...bought.type(bought.rows, { date: "2027-02-05", item: "Beef", qty: 10, cost: 9_000, paid: "Cash" }),
      { ...counts.cell("c0", 1), value: 2 },
      ...sold.type(1, { date: "2027-01-10", dish: "Stew", qty: 50 }),
      ...takings.type(1, { date: "2027-01-10", cash: 4_000, mpesa: 5_900 }),
      ...takings.type(takings.rows, { date: "2027-02-10", card: 500 }),
    ],
    expect: [
      { ...counts.cell("w0", 1), value: 1_400 }, // 2 kg at the 700 paid by then, not February's price
      { ...pl.cell("used", 0), value: 6_600 }, { ...pl.cell("gross", 0), value: 3_300 }, { ...pl.cell("recipe", 0), value: 6_500 }, { ...pl.cell("gap", 0), value: 100 },
      { ...takings.cell("diff", 1), value: -100 },
      // February has no count, so its stock is taken as unchanged.
      { ...pl.cell("used", 1), value: 9_000 }, { ...pl.cell("gap", 1), value: 0 }, { ...pl.cell("counted", 1), value: "No" },
      { ...pl.cell("open", 12), value: 1_000 }, { ...pl.cell("close", 12), value: 1_400 }, { ...pl.cell("used", 12), value: 15_600 },
    ],
  },
  {
    name: "hours and pay for a week, and mistakes are caught",
    set: [
      ...rota.type(1, { name: "A", d0: "Morning", d1: "Full day", d6: "Half day", rate: 900 }),
      ...sold.type(2, { date: "2027-01-11", dish: "Pizza", qty: 1 }), ...takings.type(2, { date: "2027-01-10", cash: 1 }),
    ],
    expect: [
      { ...rota.cell("days", 1), value: 3 }, { ...rota.cell("hours", 1), value: 24 }, { ...rota.cell("pay", 1), value: 2_700 },
      { ...sold.cell("fix", 2), value: "Pick a dish from the Menu" }, { ...takings.cell("fix", 2), value: "This day is listed twice" },
    ],
  },
  {
    name: "counted stock that was never bought here uses its first cost, not today's price",
    set: [{ ...counts.cell("c0", 2), value: 10 }],
    expect: [{ ...counts.cell("w0", 2), value: 0 }, { ...counts.cell("fix", 2), value: "Add the cost of one when you began" }, { ...counts.cell("fix", 1), value: "" }],
  },
  {
    name: "and a new market price leaves a finished month alone",
    set: [{ ...counts.cell("first", 2), value: 100 }, { ...ingredients.cell("price", 2), value: 400 }],
    expect: [{ ...counts.cell("w0", 2), value: 1_000 }, { ...counts.cell("fix", 2), value: "" }, { ...pl.cell("used", 0), value: 5_600 }],
  },
  {
    name: "stock is valued at what the newest purchases cost, and the rest at the first cost",
    set: [
      ...ingredients.type(3, { name: "Oil", buy: "litre", price: 200, use: "ml", per: 1_000 }),
      ...bought.type(2, { date: "2027-02-06", item: "Oil", qty: 10, cost: 2_000, paid: "Cash" }),
      ...bought.type(3, { date: "2027-01-06", item: "Oil", qty: 10, cost: 1_000, paid: "Cash" }),
      { ...counts.cell("c0", 3), value: 0 }, { ...counts.cell("c1", 3), value: 10 }, { ...counts.cell("c2", 3), value: 14 }, { ...counts.cell("c3", 3), value: 23 },
    ],
    // January's oil was used up, so what is left in February cost 200 a litre. April's count finds 3 more than were ever bought.
    expect: [
      { ...counts.cell("w0", 3), value: 0 }, { ...counts.cell("w1", 3), value: 2_000 }, { ...counts.cell("w2", 3), value: 2_400 }, { ...counts.cell("w3", 3), value: 3_000 },
      { ...counts.cell("fix", 3), value: "Add the cost of one when you began" },
    ],
  },
  {
    name: "and the first cost fills in what was there before",
    set: [{ ...counts.cell("first", 3), value: 90 }],
    expect: [{ ...counts.cell("w1", 3), value: 2_000 }, { ...counts.cell("w3", 3), value: 3_270 }, { ...counts.cell("fix", 3), value: "" }],
  },
  {
    name: "a shift typed twice on Setup is counted once",
    set: [{ ...setup.listCell("shifts", SHIFTS - 1), value: "Morning" }, { sheet: "Setup", cell: setup.listItemExtra("shifts", SHIFTS - 1).replace(/^Setup!|\$/g, ""), value: 8 }],
    expect: [{ ...rota.cell("hours", 1), value: 24 }],
  },
  {
    name: "a new menu price starts on its day",
    set: [
      { ...setup.cell("today"), value: "2027-03-31" },
      ...changes.type(1, { date: "2027-03-01", item: "Stew", price: 250 }), ...sold.type(3, { date: "2027-03-01", dish: "Stew", qty: 2 }),
    ],
    expect: [{ ...sold.cell("amount", 1), value: 10_000 }, { ...sold.cell("amount", 3), value: 500 }, { ...menu.cell("now", 1), value: 250 }],
  },
];

const add = <T,>(rows: T[], f: (x: T) => number) => rows.reduce((t, x) => t + f(x), 0);
const num = (v: unknown) => (typeof v === "number" ? v : 0);
const mOf = (l: Line) => (l.date as Date).getUTCMonth();
const eachCost = (name: string) => { const i = demo.ingredients.find((x) => x.name === name)!; return num(i.price) / num(i.per) / (num(i.good) || 1); };
const dishCost = (d: Line) => Math.round((add(demo.recipes.filter((x) => x.dish === d.dish), (x) => num(x.qty) * eachCost(x.item as string)) / num(d.makes) + num(d.pack)) * 100) / 100;
const stockAt = (m: number) => add(demo.counts, (c) => {
  const i = demo.ingredients[demo.counts.indexOf(c)];
  // Walk back from the newest purchase until everything counted has a cost.
  let [need, worth] = [num(c[`c${m}`]), 0];
  for (const b of demo.bought.filter((x) => x.item === i.name && mOf(x) <= m).reverse()) {
    const take = Math.min(need, num(b.qty));
    need -= take;
    worth += (take * num(b.cost)) / num(b.qty);
  }
  return Math.round((worth + need * num(c.first)) * 100) / 100;
});
const demoChecks: ExcelCheck[] = [{
  name: "demo recipe costs and profit agree with a separate sum",
  set: [],
  expect: [
    ...demo.menu.map((d, i) => ({ ...menu.cell("cost", i + 1), value: dishCost(d) })),
    ...[0, 1].flatMap((m) => {
      const sales = add(demo.takings.filter((t) => mOf(t) === m), (t) => num(t.cash) + num(t.mpesa) + num(t.card) + num(t.apps));
      const used = (m === 0 ? 14_000 : stockAt(0)) + add(demo.bought.filter((b) => mOf(b) === m), (b) => num(b.cost)) - stockAt(m);
      return [
        { ...pl.cell("sales", m), value: sales }, { ...pl.cell("used", m), value: used },
        { ...pl.cell("net", m), value: sales - used - add(demo.expenses.filter((e) => mOf(e) === m), (e) => num(e.amount)) },
      ];
    }),
    { sheet: "Profit and loss", cell: "C3", value: "" },
  ],
}];

export const cafePack: Template = {
  slug: "cafe-pack",
  preview: ["Menu", "Recipes", "Takings", "Profit and loss", ROTA],
  checks,
  demoChecks,

  async build({ demo: filled, version }) {
    const wb = newWorkbook();
    const data = (rows: Line[]) => (filled ? rows : undefined);
    const lines = (t: Table) => t.rows.toLocaleString("en-KE");
    await startSheet(wb, {
      title: "Cafe and restaurant pack",
      what: "What each dish really costs, daily takings, stock, staff rota and profit.",
      steps: [
        "On the Setup sheet, type the first month of your year, your food cost aim and the value of your stock today.",
        "List what you cook with on Ingredients, with today's market price. Change the price whenever the market does, and every dish updates.",
        "Add your dishes on Menu, then what goes in each one on Recipes. Menu shows which dishes cost too much for their price. When you change a dish's price, add a line on Price changes instead of typing over the first one.",
        "Every evening, add one line on Takings. Add the dishes sold too if you want to check the till against them.",
        "Add what you buy on Stock bought. On the last day of the month, count your stock on Stock count. For stock you had before you began, type what one cost you then.",
        "Open Profit and loss. If you used much more than the recipes say, look for waste, big portions or theft.",
      ],
      sheets: [
        ["Setup", "Your food cost aim, shifts and cost categories."],
        ["Ingredients", `Market prices and the cost of each gram or piece. Room for ${ingredients.rows}.`],
        ["Menu", `Each dish's food cost, profit and the price it needs. Room for ${menu.rows}.`],
        ["Price changes", "New menu prices, and the day each one starts."],
        ["Recipes", `What goes into each dish. Room for ${recipes.rows} lines.`],
        ["Takings", "Cash, M-Pesa, card and delivery apps for each day."],
        ["Dishes sold", `How many of each dish. Room for ${lines(sold)} lines.`],
        ["Stock bought", `Every purchase. Room for ${lines(bought)} lines.`],
        ["Stock count", "What is left at the end of each month."],
        [ROTA, "Shifts, hours and pay for one week. Print it for the wall."],
        ["Expenses", "Rent, gas, wages and other costs. Not food."],
        ["Profit and loss", "Sales, food cost, running costs and profit for each month."],
      ],
      notes: [
        "Profit uses what you bought and counted, so count your stock every month. A month with no count is treated as if the stock didn't change.",
        "What you count is valued at what you paid for the newest stock, as if the oldest is always used first.",
        "For delivery apps, type what the customer paid on Takings, and the app's commission on Expenses.",
        "The rota is for one week. Its pay is a plan: record the wages you pay on Expenses.",
        "Recipe costs use today's prices, even for dishes sold months ago.",
        "Amounts include VAT. The pack is made for a business that is not registered for VAT; if you are, ask your accountant how to take VAT out of the profit.",
      ],
      version,
      paid: true,
    });
    await setup.draw(wb, filled);
    await protect(ingredients.draw(wb, { title: "Ingredients", hint: "Example: bought by the kg, used in g, 1,000 in one. If a fifth is bone or peel, you can use 80%.", data: data(demo.ingredients), freezeCol: 2 }));
    const mn = menu.draw(wb, { title: "Menu", hint: "What each dish costs you and leaves you. Costs come from Recipes.", data: data(demo.menu), freezeCol: 2 });
    say(mn, "B3", `"Dishes above your food cost aim of "&TEXT(${setup.ref("target")},"0.0%")&": "&SUMPRODUCT(--(${menu.all("raise")}>0))&"."`, { bold: true, color: COLOR.brand });
    await protect(mn);
    await protect(changes.draw(wb, { title: "Price changes", hint: "One line each time a dish gets a new price. Dishes sold before that day keep the old one.", data: data(demo.changes) }));
    await protect(recipes.draw(wb, { title: "Recipes", hint: "One line for each ingredient in a dish, for the whole recipe and not one portion.", data: data(demo.recipes) }));
    await protect(takings.draw(wb, { title: "Takings", hint: "One line a day.", data: data(demo.takings) }));
    await protect(sold.draw(wb, { title: "Dishes sold", hint: "One line a day for each dish. The price fills in from the Menu and Price changes.", data: data(demo.sold) }));
    await protect(bought.draw(wb, { title: "Stock bought", hint: "One line for each ingredient you buy, in the unit you buy it by.", data: data(demo.bought) }));

    const sc = counts.draw(wb, { title: "Stock count", hint: "On the last day of the month, type how much of each ingredient is left. Type 0 for none.", data: data(demo.counts), freezeCol: 4 });
    for (let m = 0; m < 12; m++) {
      for (const [key, words] of [["c", "Counted, "], ["w", "Worth, "]] as const) {
        sc.getCell(`${counts.letter(`${key}${m}`)}4`).value = { formula: `"${words}"&TEXT(EDATE(${setup.ref("start")},${m}),"mmm")` } as never;
      }
    }
    await protect(sc);

    const ro = rota.draw(wb, { title: "Staff rota", hint: "Pick a shift for each day someone works, and leave days off empty.", data: data(demo.rota) });
    text(ro, "B4", "Week starting Monday", { bold: true });
    input(ro, "C4", filled ? feb(1) : null, FORMAT.date).alignment = { horizontal: "left" };
    onlyDates(ro, "C4");
    const foot = rota.last + 1;
    text(ro, `B${foot}`, "People working", { bold: true });
    DAYS.forEach((_, i) => { const c = rota.letter(`d${i}`); calc(ro, `${c}${foot}`, `COUNTA(${c}${rota.first}:${c}${rota.last})`, FORMAT.count, { bold: true, soft: true, align: "center" }); });
    for (const k of ["hours", "pay"]) { const c = rota.letter(k); calc(ro, `${c}${foot}`, `SUM(${c}${rota.first}:${c}${rota.last})`, k === "pay" ? FORMAT.moneyOrBlank : FORMAT.count, { bold: true, soft: true }); }
    await protect(ro);

    await protect(expenses.draw(wb, { title: "Expenses", hint: `${EXPENSES_HINT} Food goes on Stock bought.`, data: data(demo.expenses) }));
    await protect(await pl.draw(wb, { title: "Profit and loss", hint: "Worked out from the other sheets. Nothing to type here.", start: setup.ref("start"), labelWidth: 44, tables: [ingredients, menu, changes, recipes, takings, sold, bought, counts, expenses] }));
    await licenceSheet(wb, true);
    return wb;
  },
};
