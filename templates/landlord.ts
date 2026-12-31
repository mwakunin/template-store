// Landlord rent roll: tenants, rent, deposits, arrears, repairs and the monthly
// rental income tax.
//
// Rent is charged for every month a tenancy covers, by arithmetic on month
// numbers, so nobody types a rent line. Each raise is a line of its own with the
// month it starts, which keeps earlier months as they were.
import {
  categoryLines, costGroups, dateRules, EXPENSES_HINT, expensesTable, fixCol, inMonth, notIn, PAID_BY, quoted, Report, say,
  Setup, startField, Table, todayField, workingCol, type Line, type ReportLine,
} from "./blocks";
import {
  calc, choose, COLOR, day, FORMAT, input, licenceSheet, newWorkbook, protect, startSheet, text,
  type ExcelCheck, type Template,
} from "./kit";
import { RENTAL_RATES as R } from "./rates";

const HOMES = "Homes";
const RENT = "Rent";
const OTHER = "Water or other charges";
const DEPOSIT = "Deposit";
const BACK = "Deposit given back";
const DISCOUNT = "Discount or correction";
const PROPERTIES = 10;

const setup = new Setup(
  [
    { key: "name", label: "Landlord or business name", demo: "Baraka Rentals" },
    startField(),
    todayField(day(2027, 2, 18)),
    { key: "pay", label: "How tenants pay, for reminders", demo: "Paybill 000000" },
    { key: "tax", label: "Rental income tax on rent received", value: R.tax, format: FORMAT.rate, kind: "amount" },
    { key: "levy", label: "Housing levy on rent received", value: R.housingLevy, format: FORMAT.rate, kind: "amount" },
  ],
  costGroups([
    "Repairs and painting", "Caretaker", "Cleaning and garbage", "Water", "Electricity, shared areas", "Security", "Agent's commission",
    "Land rates and ground rent", "Insurance", "Licences and permits", "Legal and professional fees", "Loan interest", "M-Pesa and bank charges", "Other running costs",
  ]),
  [{ key: "properties", label: "Property", rows: PROPERTIES, names: [], demo: ["Baraka Court", "Thika Road Shops"], extra: { label: "Kind", values: [], demo: [HOMES, "Commercial"], list: quoted([HOMES, "Commercial"]) } }],
  [
    "Type the first month as its first day, like 1/1/2027.",
    `Rental income tax is for homes only. Pick ${HOMES} or Commercial beside each property.`,
  ],
);
const today = setup.ref("today");
/** The month a date falls in, counting the first month of the year as 0. */
const monthNo = (ref: string) => `((YEAR(${ref})-YEAR(${setup.ref("start")}))*12+MONTH(${ref})-MONTH(${setup.ref("start")}))`;

/**
 * Rent charged on tenant row r from the start of the year to the end of month k:
 * the first rent for every month, and each raise for the months since it began.
 * A raise from month s has run for end + 1 - s months, so its share is
 * (end + 1) x raise, less raise x s, and both can be added up over all raises.
 */
const rentTo = (r: number, k: string) => {
  const t = (key: string) => `Tenants!${tenants.at(key, r)}`;
  const end = `MIN(${k},${t("last")})`;
  const raises = (key: string) => `SUMIFS(${changes.all(key)},${changes.all("code")},${t("code")},${changes.all("from")},"<="&${end})`;
  return `(MAX(0,${end}-${t("first")}+1)*${t("rent")}+(${end}+1)*${raises("raise")}-${raises("raiseFrom")})`;
};
const owedFor = (r: number, more = "") => [RENT, OTHER].map((f) => `SUMIFS(${payments.all("amount")},${payments.all("code")},Tenants!${tenants.at("code", r)},${payments.all("for")},"${f}"${more})`).join("+");
const chargedTo = (r: number, more = "") => `SUMIFS(${charges.all("signed")},${charges.all("code")},Tenants!${tenants.at("code", r)}${more})`;

const tenants: Table = new Table("Tenants", 200, [
  { key: "code", label: "Account no.", width: 12, kind: "code" },
  { key: "property", label: "Property", width: 22, kind: "pick", list: setup.list("properties"), help: "Add the property on the Setup sheet first." },
  { key: "unit", label: "Unit", width: 10, kind: "code" },
  { key: "name", label: "Tenant", width: 26, kind: "text" },
  { key: "phone", label: "Phone", width: 14, kind: "code" },
  { key: "from", label: "First month of rent", width: 14, kind: "date" },
  { key: "until", label: "Last day, if left", width: 14, kind: "date" },
  { key: "rent", label: "First rent a month", width: 13, kind: "money", note: "If this changes later, don't type over it: past months would change too. Add a line on Rent changes, with the month it starts." },
  { key: "now", label: "Rent now", width: 13, kind: "calc", f: (r) => `IF(${tenants.at("code", r)}="",0,${tenants.at("rent", r)}+SUMIFS(${changes.all("raise")},${changes.all("code")},${tenants.at("code", r)},${changes.all("from")},"<="&${monthNo(today)}))` },
  { key: "open", label: "Owed at the start of the year", width: 14, kind: "money" },
  { key: "held", label: "Deposit held at the start", width: 14, kind: "money" },
  { key: "deposit", label: "Deposit you hold now", width: 14, kind: "calc", f: (r) => `IF(${tenants.at("code", r)}="",0,${tenants.at("held", r)}+SUMIFS(${payments.all("amount")},${payments.all("code")},${tenants.at("code", r)},${payments.all("for")},"${DEPOSIT}")-SUMIFS(${payments.all("amount")},${payments.all("code")},${tenants.at("code", r)},${payments.all("for")},"${BACK}"))` },
  { key: "owes", label: "Owes now", width: 14, kind: "calc", bold: true, f: (r) => `IF(${tenants.at("code", r)}="",0,${tenants.at("open", r)}+${rentTo(r, monthNo(today))}+${chargedTo(r)}-(${owedFor(r)}))` },
  fixCol(() => tenants, (r) => [
    [`${tenants.at("code", r)}=""`, "Add an account number"],
    [`COUNTIF(${tenants.all("code")},${tenants.at("code", r)})>1`, "Account number used twice"],
    [notIn(setup.list("properties"), tenants.at("property", r)), "Pick the property"],
    [`${tenants.at("name", r)}=""`, "Add the tenant's name"],
    [`${tenants.at("rent", r)}=""`, "Add the rent"],
    [`AND(${tenants.at("until", r)}<>"",${tenants.at("until", r)}<${tenants.at("from", r)})`, "Left before starting?"],
  ], 32),
  // 999 means never.
  workingCol("first", (r) => `IF(${tenants.at("code", r)}="",999,IF(${tenants.at("from", r)}="",0,MAX(0,${monthNo(tenants.at("from", r))})))`),
  workingCol("last", (r) => `IF(${tenants.at("until", r)}="",999,${monthNo(tenants.at("until", r))})`),
]);

const accountRule = (t: Table, r: number): [string, string] => [notIn(tenants.all("code"), t.at("code", r)), "Account is not on Tenants"];
const changes: Table = new Table("Rent changes", 500, [
  { key: "date", label: "From this month", width: 15, kind: "date" },
  { key: "code", label: "Account no.", width: 13, kind: "pick", list: tenants.all("code"), help: "Add the tenant on the Tenants sheet first." },
  { key: "rent", label: "New rent a month", width: 15, kind: "money" },
  { key: "name", label: "Tenant", width: 26, kind: "calc", format: "@", f: (r) => `IF(${changes.at("code", r)}="","",${tenants.find(changes.at("code", r), "code", "name", '""')}&"")` },
  { key: "was", label: "Rent before that", width: 15, kind: "calc", f: (r) => `IF(${changes.at("key", r)}=0,0,IF(${changes.at("prior", r)}=0,${tenants.find(changes.at("code", r), "code", "rent")}+0,SUMIFS(${changes.all("rent")},${changes.all("key")},${changes.at("prior", r)})))` },
  fixCol(() => changes, (r) => [
    ...dateRules(setup, changes, r),
    accountRule(changes, r),
    [`${changes.at("rent", r)}=""`, "Add the new rent"],
  ], 28),
  // The order they start in. The line number settles a tie, so the lower line counts.
  workingCol("key", (r) => `IF(OR(${changes.at("date", r)}="",${changes.at("code", r)}="",${changes.at("rent", r)}=""),0,${changes.at("date", r)}*10000+ROW())`),
  workingCol("prior", (r) => `IF(${changes.at("key", r)}=0,0,SUMPRODUCT(MAX((${changes.all("code")}=${changes.at("code", r)})*(${changes.all("key")}<${changes.at("key", r)})*${changes.all("key")})))`),
  workingCol("raise", (r) => `IF(${changes.at("key", r)}=0,0,${changes.at("rent", r)}-${changes.at("was", r)})`),
  // The first month it counts in, and the tenant's last. 999 means never.
  workingCol("from", (r) => `IF(${changes.at("key", r)}=0,999,MAX(${monthNo(changes.at("date", r))},${tenants.find(changes.at("code", r), "code", "first", "999")}))`),
  workingCol("last", (r) => `IF(${changes.at("key", r)}=0,0,${tenants.find(changes.at("code", r), "code", "last")})`),
  workingCol("raiseFrom", (r) => `${changes.at("raise", r)}*${changes.at("from", r)}`),
]);
const payments: Table = new Table("Payments", 3_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "code", label: "Account no.", width: 13, kind: "pick", list: tenants.all("code"), help: "Add the tenant on the Tenants sheet first." },
  { key: "for", label: "What for", width: 24, kind: "pick", list: quoted([RENT, OTHER, DEPOSIT, BACK]) },
  { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
  { key: "paid", label: "Paid by", width: 13, kind: "pick", list: quoted(PAID_BY.slice(0, 3)) },
  { key: "ref", label: "M-Pesa code or reference", width: 22, kind: "code" },
  { key: "name", label: "Tenant", width: 26, kind: "calc", format: "@", f: (r) => `IF(${payments.at("code", r)}="","",${tenants.find(payments.at("code", r), "code", "name", '""')}&"")` },
  { key: "property", label: "Property", width: 22, kind: "calc", format: "@", f: (r) => `IF(${payments.at("code", r)}="","",${tenants.find(payments.at("code", r), "code", "property", '""')}&"")` },
  fixCol(() => payments, (r) => [
    ...dateRules(setup, payments, r),
    accountRule(payments, r),
    [`${payments.at("for", r)}=""`, "Pick what it was for"],
    [`${payments.at("amount", r)}=""`, "Add the amount"],
    [`${payments.at("paid", r)}=""`, "Pick how it was paid"],
    // One payment may be split between rent and water, so the same code is fine once for each.
    [`IF(${payments.at("ref", r)}="",0,COUNTIFS(${payments.all("ref")},IF(${payments.at("ref", r)}="","-",${payments.at("ref", r)}),${payments.all("for")},IF(${payments.at("for", r)}="","-",${payments.at("for", r)})))>1`, "This code is here twice"],
  ], 28),
  { key: "kind", label: "Working", width: 10, kind: "calc", format: "@", hidden: true, f: (r) => `IF(${payments.at("property", r)}="","",IFERROR(INDEX(${setup.listExtra("properties")},MATCH(${payments.at("property", r)},${setup.list("properties")},0))&"",""))` },
]);
const charges: Table = new Table("Other charges", 2_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "code", label: "Account no.", width: 13, kind: "pick", list: tenants.all("code") },
  { key: "what", label: "What for", width: 26, kind: "pick", list: quoted(["Water", "Electricity", "Garbage", "Service charge", "Late fee", "Repair the tenant pays", "Other", DISCOUNT]) },
  { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
  { key: "note", label: "Note", width: 40, kind: "text" },
  fixCol(() => charges, (r) => [
    ...dateRules(setup, charges, r),
    accountRule(charges, r),
    [`${charges.at("what", r)}=""`, "Pick what it was for"],
    [`${charges.at("amount", r)}=""`, "Add the amount"],
  ], 28),
  workingCol("signed", (r) => `IF(${charges.at("what", r)}="${DISCOUNT}",-1,1)*N(${charges.at("amount", r)})`),
]);
const expenses = expensesTable(setup, {
  extra: [{ key: "property", label: "Property, if just one", width: 22, kind: "pick", list: setup.list("properties") }],
});

// --- Rent roll for one month --------------------------------------------------------------
const ROLL = "Rent roll";
const K = `'${ROLL}'!$C$5`;
const MONTH = `'${ROLL}'!$C$4`;
const T = (key: string, r: number) => `Tenants!${tenants.at(key, r - 3)}`;
const roll: Table = new Table(ROLL, tenants.rows, [
  { key: "code", label: "Account no.", width: 22, kind: "calc", format: "@", f: (r) => `${T("code", r)}&""` },
  { key: "name", label: "Tenant", width: 26, kind: "calc", format: "@", f: (r) => `${T("name", r)}&""` },
  { key: "property", label: "Property", width: 22, kind: "calc", format: "@", f: (r) => `${T("property", r)}&""` },
  { key: "unit", label: "Unit", width: 9, kind: "calc", format: "@", f: (r) => `${T("unit", r)}&""` },
  { key: "before", label: "Owed before", width: 13, kind: "calc", f: (r) => `IF(${roll.at("code", r)}="",0,${T("open", r)}+${rentTo(r - 3, `(${K}-1)`)}+${chargedTo(r - 3, `,${charges.all("date")},"<"&${MONTH}`)}-(${owedFor(r - 3, `,${payments.all("date")},"<"&${MONTH}`)}))` },
  { key: "rent", label: "Rent", width: 13, kind: "calc", f: (r) => `IF(${roll.at("code", r)}="",0,${rentTo(r - 3, K)}-${rentTo(r - 3, `(${K}-1)`)})` },
  { key: "other", label: "Water and other charges", width: 13, kind: "calc", f: (r) => `IF(${roll.at("code", r)}="",0,${chargedTo(r - 3, during(charges))})` },
  { key: "paid", label: "Paid", width: 13, kind: "calc", f: (r) => `IF(${roll.at("code", r)}="",0,${owedFor(r - 3, during(payments))})` },
  { key: "owes", label: "Owes", width: 13, kind: "calc", bold: true, f: (r) => `${roll.at("before", r)}+${roll.at("rent", r)}+${roll.at("other", r)}-${roll.at("paid", r)}` },
  {
    key: "message", label: "Reminder to send on WhatsApp or SMS", width: 122, kind: "calc", format: "@",
    f: (r) => `IF(OR(${roll.at("code", r)}="",${roll.at("owes", r)}<=0),"","Hello "&${roll.at("name", r)}&", your balance for "&${roll.at("unit", r)}&" up to "&TEXT(${MONTH},"mmmm yyyy")&" is KES "&TEXT(${roll.at("owes", r)},"#,##0")&"."&IF(${setup.ref("pay")}="",""," Please pay to "&${setup.ref("pay")}&", account "&${roll.at("code", r)}&".")&" Thank you.")`,
  },
], 8);
function during(t: Table): string { return `,${t.all("date")},">="&${MONTH},${t.all("date")},"<"&EDATE(${MONTH},1)`; }

// --- Money by month ---------------------------------------------------------------------------
const got = (m: string, what: string, more = "") => `SUMIFS(${payments.all("amount")},${payments.all("for")},"${what}"${more},${inMonth(payments, m)})`;
const no = (m: string) => String(m.charCodeAt(0) - 67); // column C is month 0
const letIn = (m: string) => `(${tenants.all("first")}<=${no(m)})*(${tenants.all("last")}>=${no(m)})`;
const money: Report = new Report("Money", [
  { heading: "Rent received" },
  ...Array.from({ length: PROPERTIES }, (_, i): ReportLine => {
    const p = setup.listItem("properties", i);
    return { key: `p${i}`, label: "", labelRef: p, f: (m) => `IF(OR(${p}="",${setup.listRepeats("properties", i)}),0,${got(m, RENT, `,${payments.all("property")},${p}`)})` };
  }),
  { key: "other", label: "Water and other charges received", f: (m) => got(m, OTHER) },
  { key: "in", label: "Total received", strong: true, f: (m) => money.sum("p0", "other", m) },
  { heading: "Running costs" },
  ...categoryLines(setup, "running", expenses),
  { key: "running", label: "Total running costs", strong: true, f: (m) => money.sum("running0", "running17", m) },
  { key: "net", label: "Left before tax", strong: true, f: (m) => `${money.ref("in", m)}-${money.ref("running", m)}` },
  { heading: "Units and arrears" },
  { key: "let", label: "Units with a tenant", f: (m) => `SUMPRODUCT(${letIn(m)})`, year: "none" },
  { key: "charged", label: "Rent charged", f: (m) => `SUMPRODUCT(${letIn(m)}*${tenants.all("rent")})+SUMIFS(${changes.all("raise")},${changes.all("from")},"<="&${no(m)},${changes.all("last")},">="&${no(m)})` },
  { key: "chargedOther", label: "Water and other charges", f: (m) => `SUMIFS(${charges.all("signed")},${inMonth(charges, m)})` },
  {
    key: "owed", label: "Tenants owe you at the end of the month", strong: true, year: "none",
    f: (m) => `${m === "C" ? `SUM(${tenants.all("open")})` : money.ref("owed", String.fromCharCode(m.charCodeAt(0) - 1))}+${money.ref("charged", m)}+${money.ref("chargedOther", m)}-${money.ref("in", m)}`,
  },
  { heading: "Not income and not a cost" },
  { key: "deposits", label: "Deposits taken, less given back", f: (m) => `${got(m, DEPOSIT)}-${got(m, BACK)}` },
  ...categoryLines(setup, "other", expenses),
]);

// --- Rental income tax ---------------------------------------------------------------------------
const tax: Table = new Table("Rental tax", 12, [
  { key: "month", label: "Month", width: 16, kind: "calc", format: FORMAT.month, f: (r) => `EDATE(${setup.ref("start")},${r - 7})` },
  { key: "rent", label: "Rent received, homes", width: 17, kind: "calc", f: (r) => `SUMIFS(${payments.all("amount")},${payments.all("for")},"${RENT}",${payments.all("kind")},"${HOMES}",${payments.all("date")},">="&${tax.at("month", r)},${payments.all("date")},"<"&EDATE(${tax.at("month", r)},1))` },
  { key: "tax", label: "Rental income tax", width: 17, kind: "calc", bold: true, f: (r) => `ROUND(${tax.at("rent", r)}*${setup.ref("tax")},2)` },
  { key: "due", label: "File and pay by", width: 15, kind: "calc", format: FORMAT.date, f: (r) => `EDATE(${tax.at("month", r)},1)+${R.dueDay - 1}` },
  { key: "levy", label: "Housing levy", width: 15, kind: "calc", f: (r) => `ROUND(${tax.at("rent", r)}*${setup.ref("levy")},2)` },
  { key: "paidOn", label: "Tax paid on", width: 15, kind: "date" },
  { key: "ref", label: "KRA payment number", width: 22, kind: "code" },
  { key: "note", label: "Watch", width: 40, kind: "calc", format: "@", warn: true, f: (r) => `IF(OR(${tax.at("tax", r)}=0,${tax.at("paidOn", r)}<>""),"",IF(${today}>${tax.at("due", r)},"Late. KRA charges penalties and interest.",IF(${today}>=${tax.at("due", r)}-7,"Due this week","")))` },
], 7);

const properties: Table = new Table("Properties", PROPERTIES, [
  { key: "name", label: "Property", width: 28, kind: "calc", format: "@", f: (r) => setup.listName("properties", r - 5) },
  { key: "let", label: "Units let now", width: 12, kind: "calc", format: FORMAT.count, f: (r) => `IF(${properties.at("name", r)}="",0,SUMPRODUCT((${tenants.all("property")}=${properties.at("name", r)})*(${tenants.all("first")}<=${monthNo(today)})*(${tenants.all("last")}>=${monthNo(today)})))` },
  { key: "in", label: "Received this year", width: 17, kind: "calc", f: (r) => `IF(${properties.at("name", r)}="",0,${[RENT, OTHER].map((f) => `SUMIFS(${payments.all("amount")},${payments.all("property")},${properties.at("name", r)},${payments.all("for")},"${f}")`).join("+")})` },
  {
    key: "costs", label: "Its own costs", width: 17, kind: "calc",
    f: (r) => `IF(${properties.at("name", r)}="",0,SUMIFS(${expenses.all("cost")},${expenses.all("property")},${properties.at("name", r)}))`,
  },
  { key: "net", label: "Left", width: 17, kind: "calc", bold: true, f: (r) => `${properties.at("in", r)}-${properties.at("costs", r)}` },
  { key: "owed", label: "Tenants owe now", width: 17, kind: "calc", f: (r) => `IF(${properties.at("name", r)}="",0,SUMIFS(${tenants.all("owes")},${tenants.all("property")},${properties.at("name", r)}))` },
]);

// --- Demo and checks -------------------------------------------------------------------------------
const jan = (n: number) => day(2027, 1, n);
const feb = (n: number) => day(2027, 2, n);
const demo = {
  tenants: [
    { code: "A1", property: "Baraka Court", unit: "A1", name: "Jane Example", phone: "0700000001", from: day(2025, 3, 1), rent: 18_000, held: 18_000 },
    { code: "A2", property: "Baraka Court", unit: "A2", name: "Peter Example", phone: "0700000002", from: day(2026, 6, 1), rent: 18_000, open: 9_000, held: 18_000 },
    { code: "A3", property: "Baraka Court", unit: "A3", name: "Mary Example", phone: "0700000003", from: day(2024, 1, 1), until: jan(31), rent: 16_500, held: 16_500 },
    { code: "A3-2", property: "Baraka Court", unit: "A3", name: "Ali Example", phone: "0700000004", from: feb(1), rent: 19_000 },
    { code: "B1", property: "Baraka Court", unit: "B1", name: "Ruth Example", phone: "0700000005", from: day(2023, 9, 1), rent: 24_000, held: 24_000 },
    { code: "SHOP4", property: "Thika Road Shops", unit: "4", name: "Baraka Office Supplies", phone: "0700000006", from: day(2026, 1, 1), rent: 25_000, held: 50_000 },
  ] as Line[],
  changes: [{ date: feb(1), code: "B1", rent: 26_000 }] as Line[],
  payments: [
    { date: jan(4), code: "A1", for: RENT, amount: 18_000, paid: "M-Pesa", ref: "TA41EXAMPL" },
    { date: jan(4), code: "A1", for: OTHER, amount: 850, paid: "M-Pesa", ref: "TA41EXAMPL" },
    { date: jan(6), code: "A2", for: RENT, amount: 20_000, paid: "M-Pesa", ref: "TA62EXAMPL" },
    { date: jan(7), code: "A3", for: RENT, amount: 16_500, paid: "Bank" },
    { date: jan(9), code: "B1", for: RENT, amount: 24_000, paid: "M-Pesa", ref: "TA93EXAMPL" },
    { date: jan(10), code: "SHOP4", for: RENT, amount: 25_000, paid: "Bank" },
    { date: jan(30), code: "A3-2", for: DEPOSIT, amount: 19_000, paid: "M-Pesa", ref: "TAU4EXAMPL" },
    { date: feb(1), code: "A3", for: BACK, amount: 14_000, paid: "M-Pesa", ref: "TB15EXAMPL" },
    { date: feb(3), code: "A1", for: RENT, amount: 18_000, paid: "M-Pesa", ref: "TB36EXAMPL" },
    { date: feb(5), code: "A3-2", for: RENT, amount: 19_000, paid: "M-Pesa", ref: "TB57EXAMPL" },
    { date: feb(8), code: "B1", for: RENT, amount: 24_000, paid: "M-Pesa", ref: "TB88EXAMPL" },
  ] as Line[],
  charges: [
    { date: jan(2), code: "A1", what: "Water", amount: 850 },
    { date: jan(2), code: "A2", what: "Water", amount: 1_200 },
    { date: feb(2), code: "A1", what: "Water", amount: 700 },
    { date: feb(2), code: "B1", what: "Water", amount: 1_100 },
    { date: feb(10), code: "A2", what: "Late fee", amount: 500 },
    { date: feb(10), code: "A1", what: DISCOUNT, amount: 200, note: "Paid for a tap washer" },
  ] as Line[],
  expenses: [
    { date: jan(15), to: "Caretaker", what: "January pay", cat: "Caretaker", amount: 8_000, paid: "M-Pesa" },
    { date: jan(20), to: "Example Plumbers", what: "Kitchen pipe, A2", cat: "Repairs and painting", property: "Baraka Court", etims: "0040061101", amount: 4_600, paid: "M-Pesa" },
    { date: feb(2), to: "Example Painters", what: "Repaint A3", cat: "Repairs and painting", property: "Baraka Court", etims: "0040061188", amount: 7_500, paid: "Bank" },
    { date: feb(4), to: "Water company", what: "January bill", cat: "Water", property: "Baraka Court", amount: 3_900, paid: "M-Pesa" },
    { date: feb(15), to: "Caretaker", what: "February pay", cat: "Caretaker", amount: 8_000, paid: "M-Pesa" },
  ] as Line[],
};

const checks: ExcelCheck[] = [
  {
    name: "rent runs from the first month to the last, with a raise in the middle",
    set: [
      { ...setup.cell("today"), value: "2027-06-15" },
      { ...setup.listCell("properties", 0), value: "Court" }, { sheet: "Setup", cell: "I6", value: HOMES },
      ...tenants.type(1, { code: "A1", property: "Court", unit: "A1", name: "One", from: "2026-05-01", rent: 10_000, open: 500 }),
      ...changes.type(1, { date: "2027-04-01", code: "A1", rent: 12_000 }),
      ...tenants.type(2, { code: "A2", property: "Court", unit: "A2", name: "Two", from: "2027-03-01", until: "2027-05-31", rent: 8_000 }),
      ...tenants.type(tenants.rows, { code: "Z9", property: "Court", unit: "Z9", name: "Last", from: "2027-06-01", rent: 7_000 }),
      ...payments.type(1, { date: "2027-02-05", code: "A1", for: RENT, amount: 15_000, paid: "M-Pesa", ref: "TX1" }),
      ...payments.type(2, { date: "2027-02-05", code: "A1", for: DEPOSIT, amount: 10_000, paid: "M-Pesa", ref: "TX1" }),
      ...payments.type(payments.rows, { date: "2027-06-03", code: "Z9", for: RENT, amount: 7_000, paid: "Cash" }),
      ...charges.type(1, { date: "2027-04-02", code: "A1", what: "Water", amount: 600 }),
      { sheet: ROLL, cell: "C4", value: "2027-04-01" },
    ],
    expect: [
      // 500 + 3 months at 10,000 + 3 at 12,000 + 600 water - 15,000. The deposit pays no rent.
      { ...tenants.cell("owes", 1), value: 52_100 }, { ...tenants.cell("deposit", 1), value: 10_000 },
      { ...tenants.cell("owes", 2), value: 24_000 }, { ...tenants.cell("owes", tenants.rows), value: 0 },
      { ...roll.cell("before", 1), value: 15_500 }, { ...roll.cell("rent", 1), value: 12_000 }, { ...roll.cell("other", 1), value: 600 }, { ...roll.cell("owes", 1), value: 28_100 },
      { ...roll.cell("rent", tenants.rows), value: 0 },
      { ...money.cell("charged", 2), value: 18_000 }, { ...money.cell("charged", 5), value: 19_000 }, { ...money.cell("let", 5), value: 2 },
      { ...money.cell("owed", 5), value: 76_100 },
      { ...tax.cell("tax", 2), value: 1_125 }, { ...tax.cell("levy", 2), value: 225 }, { ...tax.cell("due", 2), value: 46_466 }, { ...tax.cell("note", 2), value: "Late. KRA charges penalties and interest." },
      { ...payments.cell("fix", 1), value: "" }, { ...payments.cell("fix", 2), value: "" },
    ],
  },
  {
    name: "shops pay no monthly rental tax, and a code typed twice is caught",
    set: [
      { ...setup.listCell("properties", 1), value: "Shops" }, { sheet: "Setup", cell: "I7", value: "Commercial" },
      ...tenants.type(3, { code: "S1", property: "Shops", unit: "1", name: "Shop", from: "2027-01-01", rent: 30_000 }),
      ...payments.type(3, { date: "2027-02-09", code: "S1", for: RENT, amount: 30_000, paid: "Bank" }),
      ...payments.type(4, { date: "2027-02-10", code: "A1", for: RENT, amount: 15_000, paid: "M-Pesa", ref: "TX1" }),
      ...payments.type(5, { date: "2027-02-10", code: "NOBODY", for: RENT, amount: 1, paid: "Cash" }),
      ...expenses.type(1, { date: "2027-02-11", cat: "Repairs and painting", property: "Shops", amount: 4_000, paid: "Cash" }),
      ...expenses.type(2, { date: "2027-02-11", cat: "Equipment bought", property: "Shops", amount: 9_000, paid: "Cash" }),
    ],
    expect: [
      { ...tax.cell("rent", 2), value: 30_000 }, { ...money.cell("p1", 1), value: 30_000 },
      { ...payments.cell("fix", 1), value: "This code is here twice" }, { ...payments.cell("fix", 5), value: "Account is not on Tenants" },
      { ...properties.cell("costs", 2), value: 4_000 }, { ...properties.cell("net", 2), value: 26_000 },
    ],
  },
  {
    name: "a second raise leaves the months of the first one alone",
    set: [
      { ...setup.cell("today"), value: "2027-08-20" },
      ...tenants.type(4, { code: "R1", property: "Court", unit: "R1", name: "Raise", from: "2026-01-01", until: "2027-09-30", rent: 10_000 }),
      // Typed out of order, and one that starts before its tenant does.
      ...changes.type(2, { date: "2027-07-01", code: "R1", rent: 14_000 }), ...changes.type(changes.rows, { date: "2027-04-01", code: "R1", rent: 12_000 }),
      ...changes.type(3, { date: "2027-02-01", code: "A2", rent: 9_000 }),
      { sheet: ROLL, cell: "C4", value: "2027-07-01" },
    ],
    expect: [
      // January to June: 3 at 10,000 and 3 at 12,000. Then 14,000 for July and August.
      { ...roll.cell("before", 4), value: 66_000 }, { ...roll.cell("rent", 4), value: 14_000 }, { ...tenants.cell("owes", 4), value: 94_000 }, { ...tenants.cell("now", 4), value: 14_000 },
      { ...changes.cell("was", 2), value: 12_000 }, { ...changes.cell("was", changes.rows), value: 10_000 }, { ...changes.cell("fix", 2), value: "" },
      { ...tenants.cell("owes", 2), value: 27_000 },
      // A1 12,000, Z9 7,000, the shop 30,000 and R1. R1 has left by October.
      { ...money.cell("charged", 5), value: 61_000 }, { ...money.cell("charged", 6), value: 63_000 }, { ...money.cell("charged", 8), value: 63_000 }, { ...money.cell("charged", 9), value: 49_000 },
      // In March A2 pays 9,000, and A1 and R1 still pay 10,000.
      { ...money.cell("charged", 2), value: 59_000 },
    ],
  },
  {
    name: "of two raises in one month, the lower line counts",
    set: changes.type(4, { date: "2027-07-01", code: "R1", rent: 15_000 }),
    expect: [{ ...roll.cell("before", 4), value: 66_000 }, { ...roll.cell("rent", 4), value: 15_000 }, { ...tenants.cell("now", 4), value: 15_000 }],
  },
  {
    name: "a property typed twice on Setup is counted once",
    set: [{ ...setup.listCell("properties", 2), value: "Court" }],
    expect: [
      // 15,000 twice from the Court, and 30,000 from the Shops.
      { ...money.cell("p0", 1), value: 30_000 }, { ...money.cell("p2", 1), value: 0 }, { ...money.cell("in", 1), value: 60_000 },
      { ...properties.cell("name", 3), value: "" },
    ],
  },
];

// The demo year again, month by month and tenant by tenant.
const add = (rows: Line[], test: (l: Line) => boolean) => rows.filter(test).reduce((t, l) => t + (l.amount as number), 0);
const mOf = (l: Line) => (l.date as Date).getUTCMonth();
const isOwed = (l: Line) => l.for === RENT || l.for === OTHER;
function balance(t: Line, months: number): number {
  let b = (t.open as number) ?? 0;
  for (let m = 0; m < months; m++) {
    const start = day(2027, m + 1, 1);
    const end = day(2027, m + 2, 0);
    const raise = demo.changes.filter((c) => c.code === t.code && (c.date as Date) <= end).at(-1);
    if ((t.from as Date) <= end && (!t.until || (t.until as Date) >= start)) b += (raise ?? t).rent as number;
    b += add(demo.charges, (c) => c.code === t.code && mOf(c) === m && c.what !== DISCOUNT) - add(demo.charges, (c) => c.code === t.code && mOf(c) === m && c.what === DISCOUNT);
    b -= add(demo.payments, (p) => p.code === t.code && mOf(p) === m && isOwed(p));
  }
  return b;
}
const homes = new Set(demo.tenants.filter((t) => t.property === "Baraka Court").map((t) => t.code));
const demoChecks: ExcelCheck[] = [{
  name: "demo balances, tax and money agree with a separate sum",
  set: [],
  expect: [
    ...demo.tenants.map((t, i) => ({ ...tenants.cell("owes", i + 1), value: balance(t, 2) })),
    ...demo.tenants.map((t, i) => ({ ...roll.cell("before", i + 1), value: balance(t, 1) })),
    ...demo.tenants.map((t, i) => ({ ...roll.cell("owes", i + 1), value: balance(t, 2) })),
    ...[0, 1].flatMap((m) => [
      { ...money.cell("owed", m), value: demo.tenants.reduce((s, t) => s + balance(t, m + 1), 0) },
      { ...money.cell("net", m), value: add(demo.payments, (p) => isOwed(p) && mOf(p) === m) - add(demo.expenses, (e) => mOf(e) === m) },
      { ...tax.cell("tax", m + 1), value: add(demo.payments, (p) => p.for === RENT && homes.has(p.code!) && mOf(p) === m) * 0.075 },
    ]),
    { ...money.cell("deposits", 1), value: -14_000 },
    { sheet: "Money", cell: "C3", value: "" },
  ],
}];

export const landlordPack: Template = {
  slug: "landlord-rent-roll",
  preview: [ROLL, "Tenants", "Payments", "Money", "Rental tax"],
  checks,
  demoChecks,

  async build({ demo: filled, version }) {
    const wb = newWorkbook();
    const data = (rows: Line[]) => (filled ? rows : undefined);
    const lines = (t: Table) => t.rows.toLocaleString("en-KE");
    await startSheet(wb, {
      title: "Landlord rent roll",
      what: "Tenants, rent, deposits, arrears, repairs and rental income tax for up to 10 properties.",
      steps: [
        "On the Setup sheet, type the first month of your year and list your properties, each as Homes or Commercial.",
        "On the Tenants sheet, add each tenant with an account number. Use the one they type when they pay to your Paybill, such as the unit.",
        "Add each payment on the Payments sheet. If one payment covers rent and water, use two lines.",
        "Add water bills, late fees and discounts on Other charges. Rent is charged by itself every month.",
        "When a tenant's rent changes, add a line on Rent changes with the month it starts. Don't type over the first rent on Tenants, or past months change too.",
        "Open Rent roll, pick the month, and send the reminders to those who owe.",
        "Use Rental tax to see what to pay KRA and by when.",
      ],
      sheets: [
        ["Setup", "Your properties and tax rates."],
        ["Tenants", `Everyone who rents from you. Room for ${tenants.rows}.`],
        ["Rent changes", `New rents, and the month each one starts. Room for ${changes.rows}.`],
        ["Payments", `Rent, water and deposits. Room for ${lines(payments)} lines.`],
        ["Other charges", `Water, late fees, repairs and discounts. Room for ${lines(charges)} lines.`],
        [ROLL, "Each tenant's balance for the month you pick, with a reminder to send."],
        ["Expenses", "Repairs, caretaker and other costs."],
        ["Money", "Rent received, costs, units let and arrears for each month."],
        ["Properties", "What each property brings in and costs."],
        ["Rental tax", "Monthly rental income tax and when it is due."],
      ],
      notes: [
        "When a tenant leaves, type the last day and keep the line. Give the next tenant a new account number, such as A3-2, so the two accounts stay apart.",
        "A full month's rent is charged for the first and last month. For part of a month, add a line on Other charges as a discount.",
        "If a tenant had paid ahead when you started, add that amount on Payments, dated the first day of your year.",
        `Rental income tax is ${R.tax * 100}% of the rent received from homes, for landlords living in Kenya whose rent for the year is above KES ${R.yearFrom.toLocaleString("en-US")} and not above KES ${R.yearTo.toLocaleString("en-US")} (KRA guide, 2026/27). It is not for shops and offices.`,
        "KRA's guide says a 1.5% housing levy also applies to that rent, but not when to pay it. Ask KRA or your accountant.",
      ],
      version,
      paid: true,
    });
    await setup.draw(wb, filled);
    const tn = tenants.draw(wb, { title: "Tenants", hint: "One line for each tenant. Keep the line when they leave.", data: data(demo.tenants), freezeCol: 2 });
    say(tn, "B3", `"Tenants owe you KES "&TEXT(SUMIFS(${tenants.all("owes")},${tenants.all("owes")},">0"),"#,##0")&" today. Deposits you hold: KES "&TEXT(SUM(${tenants.all("deposit")}),"#,##0")&"."`, { bold: true, color: COLOR.brand });
    await protect(tn);
    await protect(changes.draw(wb, { title: "Rent changes", hint: "One line each time a tenant's rent changes. The whole month it starts in is at the new rent.", data: data(demo.changes) }));
    await protect(payments.draw(wb, { title: "Payments", hint: "One line for each payment. Split a payment that covers rent and something else.", data: data(demo.payments) }));
    await protect(charges.draw(wb, { title: "Other charges", hint: "Anything a tenant owes besides rent. A discount takes money off.", data: data(demo.charges) }));

    const ro = roll.draw(wb, { title: ROLL, hint: "Pick a month in the yellow cell.", freezeCol: 3 });
    text(ro, "B4", "Month", { bold: true });
    const month = input(ro, "C4", null, FORMAT.month);
    // The current month, kept inside the year the file covers.
    month.value = { formula: `EDATE(${setup.ref("start")},MAX(0,MIN(11,${monthNo(today)})))` } as never;
    month.alignment = { horizontal: "left" };
    choose(ro, "C4", "Money!$C$5:$N$5", "Pick a month from the list.");
    text(ro, "B5", "Month of your year, from 0", { color: COLOR.muted });
    calc(ro, "C5", monthNo("$C$4"), "0", { color: COLOR.muted, align: "left" });
    ro.getRow(5).hidden = true;
    say(ro, "D4", `"To collect: KES "&TEXT(SUM(${roll.all("before")})+SUM(${roll.all("rent")})+SUM(${roll.all("other")}),"#,##0")&".  Paid: KES "&TEXT(SUM(${roll.all("paid")}),"#,##0")&".  Still owed: KES "&TEXT(SUMIFS(${roll.all("owes")},${roll.all("owes")},">0"),"#,##0")&"."`, { bold: true, color: COLOR.brand });
    await protect(ro);

    await protect(expenses.draw(wb, { title: "Expenses", hint: `${EXPENSES_HINT} Pick a property only if the cost belongs to one.`, data: data(demo.expenses) }));
    await protect(await money.draw(wb, { title: "Money", hint: "Rent counts in the month you receive it. Nothing to type here.", start: setup.ref("start"), tables: [tenants, changes, payments, charges, expenses] }));
    await protect(properties.draw(wb, { title: "Properties", hint: "Costs that belong to no single property are left out here, and are on the Money sheet." }));

    const tx = tax.draw(wb, { title: "Monthly rental income tax", hint: "For homes only, on the rent you received in the month. Type the date once you have paid." });
    const yearRent = `SUM(${tax.all("rent")})`;
    say(tx, "B3", `"Rent received from homes this year: KES "&TEXT(${yearRent},"#,##0")&".  Tax: KES "&TEXT(SUM(${tax.all("tax")}),"#,##0")&"."`, { bold: true, color: COLOR.brand });
    say(tx, "B4", `IF(${yearRent}>${R.yearTo},"Above KES ${R.yearTo.toLocaleString("en-US")}, this tax doesn't apply: the rent goes in your yearly income tax return.",IF(${yearRent}<=${R.yearFrom},"The tax applies when a year's rent from homes is above KES ${R.yearFrom.toLocaleString("en-US")}. If yours will stay below it, you don't pay it.",""))`, { bold: true, color: COLOR.alert });
    await protect(tx);
    await licenceSheet(wb, true);
    return wb;
  },
};
