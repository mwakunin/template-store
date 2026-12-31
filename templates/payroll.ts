// Payroll register: a year of monthly pay for up to 50 staff, with the figures
// for KRA, NSSF and SHA, payslips and P9 figures.
//
// Pay and rates both run forward: a month starts with the month before, so a
// raise or a new rate is typed once, in the month it starts, and the months
// already paid stay as they were.
import {
  notIn, quoted, Report, say, Setup, Table, type Col, type Line, type ReportLine,
} from "./blocks";
import {
  addSheet, banner, BOX, calc, choose, COLOR, column, day, FORMAT, headers, input, licenceSheet, newWorkbook,
  protect, startSheet, text, type ExcelCheck, type Template,
} from "./kit";
import { calculatePay, PAYE_RATES as R, type PayInputs } from "./rates";

const STAFF = 50;
const PAY_WAYS = ["M-Pesa", "Bank", "Cash"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const TAB = MONTHS.map((m) => m.slice(0, 3));

const setup = new Setup([
  { key: "name", label: "Employer's name", demo: "Baraka Office Supplies" },
  { key: "pin", label: "Employer's KRA PIN", demo: "P059876543A" },
  { key: "nssf", label: "Employer's NSSF number", demo: "00000000" },
  { key: "sha", label: "Employer's SHA number", demo: "00000000" },
  { key: "year", label: "Year", value: 2027, format: "0" },
  { key: "days", label: "Working days in a month, for unpaid days", value: 26, format: "0", kind: "amount" },
], [], [], ["One unpaid day takes off a month's basic pay and allowances divided by the working days above. Use the number in your contracts."]);

// --- Rates, one column a month --------------------------------------------------
const RATE_ROWS = [
  ...R.bands.map((b, i) => ({ key: `from${i}`, label: `PAYE band ${i + 1}: pay above`, value: b.from, format: "#,##0" })),
  ...R.bands.map((b, i) => ({ key: `rate${i}`, label: `PAYE band ${i + 1}: rate`, value: b.rate, format: FORMAT.percent })),
  { key: "relief", label: "Personal relief", value: R.personalRelief, format: "#,##0" },
  { key: "insRate", label: "Insurance relief, share of premiums", value: R.insuranceReliefRate, format: FORMAT.rate },
  { key: "insCap", label: "Insurance relief, most in a month", value: R.insuranceReliefCap, format: "#,##0" },
  { key: "nssfRate", label: "NSSF, employee and employer each", value: R.nssfRate, format: FORMAT.rate },
  { key: "nssfLow", label: "NSSF lower limit (Tier I)", value: R.nssfLowerLimit, format: "#,##0" },
  { key: "nssfHigh", label: "NSSF upper limit (Tier II)", value: R.nssfUpperLimit, format: "#,##0" },
  { key: "nssfExtra", label: "NSSF: share of overtime and bonuses it is charged on", value: R.nssfShareOfExtras, format: "0%" },
  { key: "shifRate", label: "SHIF, employee only", value: R.shifRate, format: FORMAT.rate },
  { key: "shifMin", label: "SHIF, least in a month", value: R.shifMinimum, format: "#,##0" },
  { key: "levy", label: "Housing Levy, employee and employer each", value: R.housingLevyRate, format: FORMAT.rate },
  { key: "penCap", label: "Pension before tax, most in a month", value: R.pensionCap, format: "#,##0" },
  { key: "penShare", label: "Pension before tax, share of basic pay", value: R.pensionShareOfBasic, format: FORMAT.rate },
  { key: "mortCap", label: "Mortgage interest before tax, most in a month", value: R.mortgageInterestCap, format: "#,##0" },
  { key: "medCap", label: "Medical fund before tax, most in a month", value: R.medicalFundCap, format: "#,##0" },
  { key: "nita", label: "NITA levy for each employee, paid by the employer", value: R.nitaLevy, format: "#,##0" },
] as const;
const RATES_FIRST = 6;
const rateRow = (key: string) => {
  const i = RATE_ROWS.findIndex((x) => x.key === key);
  if (i < 0) throw new Error(`No rate "${key}"`);
  return RATES_FIRST + i;
};
const CHECKED = 5;
const STEP_FIRST = RATES_FIRST + RATE_ROWS.length + 1;
const rateCol = (m: number) => column(3 + m);
const rate = (key: string, m: number) => `Rates!$${rateCol(m)}$${rateRow(key)}`;

// --- Staff --------------------------------------------------------------------------
const staff: Table = new Table("Staff", STAFF, [
  { key: "no", label: "Staff no.", width: 10, kind: "code" },
  { key: "name", label: "Name", width: 26, kind: "text" },
  { key: "id", label: "ID number", width: 13, kind: "code" },
  { key: "pin", label: "KRA PIN", width: 15, kind: "code" },
  { key: "nssf", label: "NSSF number", width: 14, kind: "code" },
  { key: "sha", label: "SHA number", width: 16, kind: "code" },
  { key: "from", label: "Started", width: 13, kind: "date" },
  { key: "until", label: "Last day, if left", width: 13, kind: "date" },
  { key: "relief", label: "Personal relief here?", width: 11, kind: "pick", list: quoted(["Yes", "No"]), help: "No if this person claims the relief at another job." },
  { key: "by", label: "Paid by", width: 11, kind: "pick", list: quoted(PAY_WAYS) },
  { key: "account", label: "Phone, or bank and account", width: 28, kind: "code" },
  { key: "basic", label: "Basic pay", width: 13, kind: "money" },
  { key: "allow", label: "Regular allowances", width: 13, kind: "money" },
  { key: "pension", label: "Pension besides NSSF", width: 13, kind: "money" },
  { key: "medical", label: "Retirement medical fund", width: 13, kind: "money" },
  { key: "insurance", label: "Insurance premiums, for relief", width: 14, kind: "money" },
  { key: "mortgage", label: "Mortgage interest, for relief", width: 14, kind: "money" },
  { key: "loans", label: "Loan, SACCO, HELB", width: 13, kind: "money" },
  {
    key: "fix", label: "Fix this", width: 30, kind: "calc", format: "@", warn: true,
    f: (r) => {
      const c = (k: string) => staff.at(k, r);
      // Compared cell by cell, because COUNTIF takes the staff numbers 1 and 001 for the same one.
      const twice = (k: string) => `SUMPRODUCT(--(${staff.all(k)}=${c(k)}))>1`;
      return `IF(AND(${c("no")}="",${c("name")}="",${c("basic")}=""),"",IF(${c("name")}="","Add the name",IF(${twice("label")},"Listed twice? Add staff numbers",IF(AND(${c("no")}<>"",${twice("no")}),"Staff no. is used twice",IF(${c("pin")}="","Add the KRA PIN",IF(${c("relief")}="","Personal relief: Yes or No?",IF(${c("by")}="","Pick how they are paid",IF(${c("basic")}="","Add the basic pay",IF(AND(${c("until")}<>"",${c("until")}<${c("from")}),"Left before starting?","")))))))))`;
    },
  },
  // Two people can share a name, so a person is picked by name and staff number.
  { key: "label", label: "Working", width: 10, kind: "calc", format: "@", hidden: true, f: (r) => `IF(${staff.at("name", r)}="","",${staff.at("name", r)}&IF(${staff.at("no", r)}="",""," ("&${staff.at("no", r)}&")"))` },
]);

// --- One sheet for each month ---------------------------------------------------------
const months: Table[] = MONTHS.map((_, m) => {
  const t = (): Table => months[m];
  const at = (k: string, r: number) => t().at(k, r);
  const who = (k: string, r: number) => `Staff!${staff.at(k, r)}`;
  const start = `DATE(${setup.ref("year")},${m + 1},1)`;
  /** Carries on from the month before; January starts from the Staff sheet. */
  const before = (key: string, r: number) => (m === 0 ? who(key, r) : `${TAB[m - 1]}!${months[m - 1].at(key, r)}`);
  const runsOn = (key: string, label: string): Col => ({ key, label, width: 13, kind: "money", start: (r) => before(key, r) });
  const money = (key: string, label: string, f: (r: number) => string, bold = false): Col => ({ key, label, width: 13, kind: "calc", bold, f });
  const working = (key: string, f: (r: number) => string): Col => ({ key, label: "Working", width: 11, kind: "calc", hidden: true, f });
  const share = (r: number) => `(1-MIN(1,${at("days", r)}/${setup.ref("days")}))`;
  const bandRange = `Rates!$${rateCol(m)}$${rateRow("from0")}:$${rateCol(m)}$${rateRow("from4")}`;
  const stepRange = `Rates!$${rateCol(m)}$${STEP_FIRST}:$${rateCol(m)}$${STEP_FIRST + 4}`;
  const ifOn = (r: number, f: string) => `IF(${at("on", r)}=0,0,${f})`;
  return new Table(TAB[m], STAFF, [
    { key: "name", label: "Name", width: 28, kind: "calc", format: "@", f: (r) => `${who("label", r)}&""` },
    runsOn("basic", "Basic pay"),
    runsOn("allow", "Regular allowances"),
    { key: "extra", label: "Overtime", width: 13, kind: "money" },
    { key: "oneOff", label: "Bonus", width: 13, kind: "money" },
    { key: "leave", label: "Leave allowance", width: 13, kind: "money" },
    { key: "days", label: "Unpaid days", width: 9, kind: "count" },
    runsOn("pension", "Pension besides NSSF"),
    runsOn("medical", "Retirement medical fund"),
    runsOn("insurance", "Insurance premiums, for relief"),
    runsOn("mortgage", "Mortgage interest, for relief"),
    runsOn("loans", "Loan, SACCO, HELB"),
    { key: "advance", label: "Advance, other deductions", width: 13, kind: "money" },
    { key: "claims", label: "Personal relief here?", width: 11, kind: "pick", list: quoted(["Yes", "No"]), help: "No if this person claims the relief at another job.", start: (r) => `${before(m === 0 ? "relief" : "claims", r)}&""` },
    money("gross", "Gross pay", (r) => ifOn(r, `ROUND((${at("basic", r)}+${at("allow", r)})*${share(r)}+${at("extra", r)}+${at("oneOff", r)}+${at("leave", r)},2)`), true),
    money("nssf", "NSSF", (r) => `ROUND(MIN(${at("nssfPay", r)},${rate("nssfHigh", m)})*${rate("nssfRate", m)},2)`),
    money("shif", "SHIF", (r) => `IF(${at("gross", r)}>0,ROUND(MAX(${at("gross", r)}*${rate("shifRate", m)},${rate("shifMin", m)}),2),0)`),
    // KRA charges it on basic pay and regular allowances, so not on a bonus or leave allowance. See rates.ts.
    money("levy", "Housing Levy", (r) => ifOn(r, `ROUND((${at("gross", r)}-${at("oneOff", r)}-${at("leave", r)})*${rate("levy", m)},2)`)),
    money("paye", "PAYE", (r) => `ROUND(MAX(0,${at("tax", r)}-${at("relief", r)}-${at("insRelief", r)}),2)`),
    money("other", "Other deductions", (r) => ifOn(r, `${at("pension", r)}+${at("medical", r)}+${at("loans", r)}+${at("advance", r)}`)),
    money("net", "Net pay", (r) => `${at("gross", r)}-SUM(${at("nssf", r)}:${at("other", r)})`, true),
    { key: "by", label: "Paid by", width: 11, kind: "pick", list: quoted(PAY_WAYS), start: (r) => `${before("by", r)}&""` },
    { key: "account", label: "Phone, or bank and account", width: 28, kind: "code", start: (r) => `${before("account", r)}&""` },
    money("employer", "Employer pays on top", (r) => `${at("nssf", r)}+${at("levy", r)}+IF(${at("gross", r)}>0,${rate("nita", m)},0)`),
    {
      key: "fix", label: "Fix this", width: 32, kind: "calc", format: "@", warn: true,
      // The Employment Act keeps deductions to two thirds of the pay.
      f: (r) => `IF(${at("on", r)}=0,"",IF(${at("net", r)}<0,"Deductions are more than the pay",IF(ROUND(${at("net", r)}*3,2)<${at("gross", r)},"Take-home is under a third of pay",IF(${at("days", r)}>${setup.ref("days")},"More unpaid days than working days",IF(${notIn(`{${PAY_WAYS.map((w) => `"${w}"`).join(",")}}`, at("by", r))},"Pick how they are paid","")))))`,
    },
    working("on", (r) => `IF(${who("name", r)}="",0,IF(AND(${who("from", r)}<=EOMONTH(${start},0),OR(${who("until", r)}="",${who("until", r)}>=${start})),1,0))`),
    // The pay NSSF is charged on: not leave allowance, and overtime and bonuses by the share on Rates. See rates.ts.
    working("nssfPay", (r) => ifOn(r, `${at("gross", r)}-${at("leave", r)}-(1-${rate("nssfExtra", m)})*(${at("extra", r)}+${at("oneOff", r)})`)),
    working("cut", (r) => ifOn(r, `ROUND((${at("basic", r)}+${at("allow", r)})*(1-${share(r)}),2)`)),
    // The pension limit is a share of the basic pay actually paid.
    working("penOk", (r) => `MIN(${at("nssf", r)}+${ifOn(r, at("pension", r))},${rate("penCap", m)},${at("basic", r)}*${share(r)}*${rate("penShare", m)})`),
    working("medOk", (r) => ifOn(r, `MIN(${at("medical", r)}+0,${rate("medCap", m)})`)),
    working("mortOk", (r) => ifOn(r, `MIN(${at("mortgage", r)}+0,${rate("mortCap", m)})`)),
    working("taxable", (r) => `MAX(0,${at("gross", r)}-${at("penOk", r)}-${at("shif", r)}-${at("levy", r)}-${at("medOk", r)}-${at("mortOk", r)})`),
    working("tax", (r) => `ROUND(SUMPRODUCT((${at("taxable", r)}>${bandRange})*(${at("taxable", r)}-${bandRange})*${stepRange}),2)`),
    working("relief", (r) => `IF(OR(${at("gross", r)}=0,${at("claims", r)}="No"),0,${rate("relief", m)})`),
    working("insRelief", (r) => ifOn(r, `ROUND(MIN(${at("insurance", r)}*${rate("insRate", m)},${rate("insCap", m)}),2)`)),
  ]);
});

// --- Month end: the chosen month, ready to pay, file and print ---------------------------
const END = "Month end";
const MONTH_NO = `'${END}'!$C$5`;
const chosen = (key: string, r: number) => `CHOOSE(${MONTH_NO},${months.map((t, m) => `${TAB[m]}!${t.at(key, r)}`).join(",")})`;
const chosenRate = (key: string) => `INDEX(Rates!$C$${rateRow(key)}:$N$${rateRow(key)},1,${MONTH_NO})`;
const fromMonth = (key: string, label: string, width = 13, hidden = false): Col => ({ key, label, width, kind: "calc", hidden, f: (r) => `IF(${returns.at("on", r)}=0,0,${chosen(key, r)})` });
/** Words from the month's sheet, so a later change leaves an older month's figures alone. */
const wordsFromMonth = (key: string, label: string, width: number): Col => ({ ...fromMonth(key, label, width), format: "@", f: (r) => `IF(${returns.at("on", r)}=0,"",${chosen(key, r)}&"")` });
const fromStaff = (key: string, label: string, width: number): Col => ({ key, label, width, kind: "calc", format: "@", f: (r) => `IF(${returns.at("on", r)}=0,"",Staff!${staff.at(key, r)}&"")` });

// The columns from the PIN to the PAYE follow the order of KRA's guide to sheet B.
const returns: Table = new Table("Returns", STAFF, [
  fromStaff("pin", "KRA PIN", 15),
  fromStaff("name", "Name", 26),
  fromMonth("gross", "Total cash pay"),
  fromMonth("shif", "SHIF"),
  { key: "pensionAll", label: "NSSF and other pension", width: 13, kind: "calc", f: (r) => `IF(${returns.at("on", r)}=0,0,${chosen("nssf", r)}+${chosen("pension", r)})` },
  fromMonth("medical", "Medical fund"),
  fromMonth("mortgage", "Mortgage interest"),
  fromMonth("levy", "Housing Levy"),
  fromMonth("relief", "Personal relief"),
  fromMonth("insRelief", "Insurance relief"),
  { ...fromMonth("paye", "PAYE"), bold: true },
  fromStaff("id", "ID number", 13),
  fromStaff("nssf", "NSSF number", 14),
  { key: "tier1", label: "NSSF Tier I, both shares", width: 13, kind: "calc", f: (r) => `2*ROUND(MIN(${returns.at("nssfPay", r)},${chosenRate("nssfLow")})*${chosenRate("nssfRate")},2)` },
  { key: "tier2", label: "NSSF Tier II, both shares", width: 13, kind: "calc", f: (r) => `2*${returns.at("nssfOwn", r)}-${returns.at("tier1", r)}` },
  fromStaff("sha", "SHA number", 16),
  { ...fromMonth("net", "Net pay"), bold: true },
  wordsFromMonth("by", "Paid by", 10),
  wordsFromMonth("account", "Phone, or bank and account", 28),
  { key: "on", label: "Working", width: 10, kind: "calc", hidden: true, f: (r) => `IF(${chosen("gross", r)}+ABS(${chosen("net", r)})>0,1,0)` },
  { key: "slot", label: "Working", width: 10, kind: "calc", hidden: true, f: (r) => `IF(${returns.at("on", r)}=0,0,SUM(${returns.upTo("on", r)}))` },
  { key: "nssfOwn", label: "Working", width: 10, kind: "calc", hidden: true, f: (r) => `IF(${returns.at("on", r)}=0,0,${chosen("nssf", r)})` },
  ...["basic", "allow", "extra", "oneOff", "leave", "cut", "nssfPay", "pension", "loans", "advance"].map((k) => fromMonth(k, "Working", 10, true)),
  { ...fromStaff("no", "Working", 10), hidden: true },
]);
const total = (key: string) => `SUM(${returns.all(key)})`;
const netBy = (by: string) => `SUMIFS(${returns.all("net")},${returns.all("by")},"${by}")`;
const payTo: { what: string; f: string; due?: boolean }[] = [
  { what: "PAYE, to KRA", f: total("paye"), due: true },
  { what: "Housing Levy, both shares, to KRA", f: `2*${total("levy")}`, due: true },
  { what: "NITA levy, to KRA", f: `${total("on")}*${chosenRate("nita")}`, due: true },
  { what: "NSSF, both shares", f: `${total("tier1")}+${total("tier2")}`, due: true },
  { what: "SHIF, to SHA", f: total("shif"), due: true },
  { what: "Pension and medical funds", f: `${total("pension")}+${total("medical")}` },
  { what: "Loans, SACCO and HELB", f: total("loans") },
  { what: "Net pay by M-Pesa", f: netBy("M-Pesa") },
  { what: "Net pay by bank", f: netBy("Bank") },
  { what: "Net pay in cash", f: netBy("Cash") },
];
const PAY_FIRST = 9;
const PAY_TOTAL = PAY_FIRST + payTo.length;
const endCell = (what: string) => ({ sheet: END, cell: `C${PAY_FIRST + payTo.findIndex((p) => p.what === what)}` });

// --- The year ------------------------------------------------------------------------------
const letterMonth = (m: string) => m.charCodeAt(0) - 67; // column C is January
const sumOf = (key: string, m: string) => { const i = letterMonth(m); return `SUM(${months[i].all(key)})`; };
const yearLine = (key: string, label: string, strong = false): ReportLine => ({ key, label, strong, f: (m) => sumOf(key, m) });
const year: Report = new Report("Year", [
  { key: "on", label: "Staff paid", f: (m) => { const i = letterMonth(m); return `SUMPRODUCT(--(${months[i].all("gross")}>0))`; }, year: "none" },
  yearLine("gross", "Gross pay", true),
  yearLine("nssf", "NSSF"), yearLine("shif", "SHIF"), yearLine("levy", "Housing Levy"), yearLine("paye", "PAYE"), yearLine("other", "Other deductions"),
  yearLine("net", "Net pay", true),
  { heading: "What it costs you" },
  { key: "gross2", label: "Gross pay", f: (m) => year.ref("gross", m) },
  yearLine("employer", "NSSF, Housing Levy and NITA you pay on top"),
  { key: "cost", label: "Total cost of staff", strong: true, f: (m) => `${year.ref("gross2", m)}+${year.ref("employer", m)}` },
]);

// --- P9 figures --------------------------------------------------------------------------------
const P9 = "P9 figures";
/** Label, width and formula for month m (0 to 11), written on row r. */
const p9Cols: [string, number, (m: number, r: number) => string][] = [
  ["A. Basic pay", 13, (m) => ofMonth(m, "basicPaid")],
  ["Allowances and other cash pay", 14, (_, r) => `E${r}-C${r}`],
  ["D. Total gross pay", 13, (m) => ofMonth(m, "gross")],
  ["E1. 30% of A", 12, (m, r) => `ROUND(C${r}*${rate("penShare", m)},2)`],
  ["E2. Pension paid", 12, (m, r) => `IF(E${r}=0,0,${ofMonth(m, "nssf")}+${ofMonth(m, "pension")})`],
  ["E3. Most allowed", 12, (m, r) => `IF(E${r}=0,0,${rate("penCap", m)})`],
  ["F. Housing Levy", 12, (m) => ofMonth(m, "levy")],
  ["G. SHIF", 12, (m) => ofMonth(m, "shif")],
  ["H. Medical fund", 12, (m) => ofMonth(m, "medOk")],
  ["I. Mortgage interest", 12, (m) => ofMonth(m, "mortOk")],
  ["J. Total deductions", 13, (_, r) => `MIN(F${r}:H${r})+SUM(I${r}:L${r})`],
  ["K. Chargeable pay", 13, (m) => ofMonth(m, "taxable")],
  ["L. Tax charged", 13, (m) => ofMonth(m, "tax")],
  ["M. Personal relief", 12, (m) => ofMonth(m, "relief")],
  ["N. Insurance relief", 12, (m) => ofMonth(m, "insRelief")],
  ["O. PAYE", 13, (m) => ofMonth(m, "paye")],
];
const P9_FIRST = 10;
/** Month 12 is the total. */
const p9Cell = (label: string, month: number) => ({ sheet: P9, cell: `${column(3 + p9Cols.findIndex((c) => c[0] === label))}${P9_FIRST + month}` });
/** One employee's figure for month m, 0 to 11. Zero until someone on the list is picked. */
const ofMonth = (m: number, key: string): string => {
  const x = (k: string) => `INDEX(${months[m].all(k)},$C$5)`;
  if (key === "basicPaid") return `IF($C$5=0,0,IF(${x("on")}=0,0,ROUND(${x("basic")}*(1-MIN(1,${x("days")}/${setup.ref("days")})),2)))`;
  return `IF($C$5=0,0,N(${x(key)}))`;
};

// --- Demo and checks -----------------------------------------------------------------------------
const demoStaff: Line[] = [
  { no: "001", name: "Achieng Example", id: "00000001", pin: "A000000001A", nssf: "0000000001", sha: "CR0000001-1", from: day(2024, 3, 1), relief: "Yes", by: "Bank", account: "Example Bank 0100000000001", basic: 85_000, allow: 15_000, pension: 4_000, insurance: 3_500 },
  { no: "002", name: "Brian Example", id: "00000002", pin: "A000000002B", nssf: "0000000002", sha: "CR0000002-2", from: day(2025, 7, 1), relief: "Yes", by: "M-Pesa", account: "0700000002", basic: 40_000, allow: 10_000, loans: 3_000 },
  { no: "003", name: "Chebet Example", id: "00000003", pin: "A000000003C", nssf: "0000000003", sha: "CR0000003-3", from: day(2026, 1, 5), relief: "Yes", by: "M-Pesa", account: "0700000003", basic: 24_000 },
  { no: "004", name: "David Example", id: "00000004", pin: "A000000004D", nssf: "0000000004", sha: "CR0000004-4", from: day(2027, 2, 1), relief: "Yes", by: "M-Pesa", account: "0700000004", basic: 18_000, allow: 2_000 },
];
const pay = (basic: number, rest: Partial<PayInputs> = {}): PayInputs => ({ basic, allowances: 0, pension: 0, insurance: 0, mortgageInterest: 0, medicalFund: 0, ...rest });
const demoPay = [pay(85_000, { allowances: 15_000, pension: 4_000, insurance: 3_500 }), pay(40_000, { allowances: 10_000 }), pay(24_000), pay(18_000, { allowances: 2_000 })];
const cents = (n: number) => Math.round(n * 100) / 100;

/** The independent calculation, compared with one line of a month sheet. */
const line = (m: number, n: number, i: PayInputs) => {
  const e = calculatePay(i);
  return (["gross", "nssf", "shif", "paye"] as const).map((k) => ({ ...months[m].cell(k, n), value: cents(e[k]) }))
    .concat([{ ...months[m].cell("levy", n), value: cents(e.housingLevy) }, { ...months[m].cell("net", n), value: cents(e.net) }]);
};
const hire = (n: number, basic: number, rest: Record<string, string | number> = {}) =>
  staff.type(n, { name: `Person ${n}`, pin: `A00000000${n}Z`, from: "2020-01-01", relief: "Yes", by: "M-Pesa", basic, ...rest });

const checks: ExcelCheck[] = [
  {
    name: "pay agrees with the separate calculation in every band, with other boxes blank",
    set: [
      ...hire(1, 50_000), ...hire(2, 8_000), ...hire(3, 24_000), ...hire(4, 108_000), ...hire(5, 500_000), ...hire(6, 1_000_000),
      ...hire(7, 60_000, { allow: 25_000 }),
      ...hire(8, 400_000, { pension: 50_000, insurance: 60_000, mortgage: 45_000, medical: 20_000 }),
      ...hire(9, 20_000, { allow: 60_000, pension: 10_000 }),
      ...hire(STAFF, 32_000),
    ],
    expect: [
      ...line(0, 1, pay(50_000)),
      // Typed in by hand from the payroll plan's worked example.
      { ...months[0].cell("paye", 1), value: 5_845.85 }, { ...months[0].cell("net", 1), value: 39_029.15 },
      ...line(0, 2, pay(8_000)), ...line(0, 3, pay(24_000)), ...line(0, 4, pay(108_000)), ...line(0, 5, pay(500_000)), ...line(0, 6, pay(1_000_000)),
      ...line(0, 7, pay(60_000, { allowances: 25_000 })),
      ...line(0, 8, pay(400_000, { pension: 50_000, insurance: 60_000, mortgageInterest: 45_000, medicalFund: 20_000 })),
      ...line(0, 9, pay(20_000, { allowances: 60_000, pension: 10_000 })),
      ...line(11, STAFF, pay(32_000)),
      { ...staff.cell("fix", 1), value: "" },
    ],
  },
  {
    name: "a raise starts in its month and carries on; earlier months stay",
    set: [{ ...months[4].cell("basic", 1), value: 60_000 }],
    expect: [...line(3, 1, pay(50_000)), ...line(4, 1, pay(60_000)), ...line(11, 1, pay(60_000))],
  },
  {
    name: "a new rate starts in its month and carries on",
    // The change proposed for 2027: the first 32,333 free of tax, and no personal relief.
    set: [
      { sheet: "Rates", cell: `${rateCol(5)}${rateRow("rate0")}`, value: 0 }, { sheet: "Rates", cell: `${rateCol(5)}${rateRow("rate1")}`, value: 0 },
      { sheet: "Rates", cell: `${rateCol(5)}${rateRow("relief")}`, value: 0 }, { sheet: "Rates", cell: `${rateCol(5)}${rateRow("nssfHigh")}`, value: 50_000 },
    ],
    expect: [
      ...line(4, 1, pay(60_000)),
      // 60,000 less NSSF 3,000, SHIF 1,650 and levy 900 is 54,450; 30% of what is above 32,333.
      { ...months[5].cell("nssf", 1), value: 3_000 }, { ...months[5].cell("paye", 1), value: 6_635.1 }, { ...months[11].cell("paye", 1), value: 6_635.1 },
    ],
  },
  {
    name: "one-off pay and unpaid days last one month, and people are paid only while employed",
    set: [
      { ...months[0].cell("extra", 3), value: 6_000 }, { ...months[0].cell("days", 3), value: 13 },
      ...staff.type(2, { until: "2027-02-10" }), ...staff.type(4, { from: "2027-03-15" }),
      { ...months[0].cell("advance", 7), value: 50_000 },
    ],
    expect: [
      { ...months[0].cell("gross", 3), value: 18_000 }, { ...months[1].cell("gross", 3), value: 24_000 },
      { ...months[1].cell("gross", 2), value: 8_000 }, { ...months[2].cell("gross", 2), value: 0 }, { ...months[2].cell("net", 2), value: 0 },
      { ...months[1].cell("gross", 4), value: 0 }, { ...months[2].cell("gross", 4), value: 108_000 },
      { ...months[0].cell("fix", 7), value: "Take-home is under a third of pay" },
    ],
  },
  {
    name: "Housing Levy and NSSF on a bonus, overtime and leave allowance, which are all taxed",
    set: [
      ...hire(10, 50_000), ...hire(11, 50_000), ...hire(12, 50_000), ...hire(13, 5_000), { ...months[0].cell("leave", 12), value: 10_000 }, { ...months[0].cell("leave", 13), value: 10_000 },
      { ...months[0].cell("oneOff", 10), value: 10_000 }, { ...months[0].cell("extra", 11), value: 10_000 },
    ],
    expect: [
      { ...months[0].cell("gross", 10), value: 60_000 }, { ...months[0].cell("levy", 10), value: 750 }, ...line(0, 10, pay(50_000, { oneOff: 10_000 })),
      { ...months[0].cell("levy", 11), value: 900 }, ...line(0, 11, pay(50_000, { overtime: 10_000 })),
      { ...months[1].cell("gross", 10), value: 50_000 },
      { ...months[0].cell("nssf", 10), value: 3_600 }, { ...months[0].cell("nssf", 11), value: 3_600 },
      // Leave allowance: NSSF 3,000, SHIF 1,650 and levy 750 leave 54,600 to tax, which is 11,163.35 less the relief.
      { ...months[0].cell("nssf", 12), value: 3_000 }, { ...months[0].cell("paye", 12), value: 8_763.35 }, ...line(0, 12, pay(50_000, { leave: 10_000 })),
      // 6% of 5,000 from each side, all of it under the lower limit.
      { ...returns.cell("tier1", 13), value: 600 }, { ...returns.cell("tier2", 13), value: 0 },
    ],
  },
  {
    name: "NSSF can leave out overtime and bonuses from one month on",
    set: [
      { sheet: "Rates", cell: `${rateCol(11)}${rateRow("nssfExtra")}`, value: 0 },
      ...[10, 11].flatMap((m) => [{ ...months[m].cell("extra", 3), value: 4_000 }, { ...months[m].cell("oneOff", 3), value: 2_000 }]),
    ],
    // 6% of 30,000, then of 24,000.
    expect: [{ ...months[10].cell("nssf", 3), value: 1_800 }, { ...months[11].cell("nssf", 3), value: 1_440 }, { ...months[11].cell("gross", 3), value: 30_000 }],
  },
  {
    name: "a new way of being paid starts in its month, and the months before keep the old one",
    set: [{ ...months[6].cell("by", 9), value: "Bank" }, { ...months[6].cell("account", 9), value: "Example Bank 1" }, { sheet: END, cell: "C4", value: "January" }],
    expect: [
      { ...months[5].cell("by", 9), value: "M-Pesa" }, { ...months[11].cell("by", 9), value: "Bank" }, { ...months[11].cell("account", 9), value: "Example Bank 1" },
      { ...endCell("Net pay by bank"), value: 0 }, { ...returns.cell("by", 9), value: "M-Pesa" },
    ],
  },
  {
    name: "and the month end follows the month that is picked",
    set: [{ sheet: END, cell: "C4", value: "August" }, { ...months[7].cell("by", 8), value: "Cheque" }],
    expect: [
      { ...returns.cell("by", 9), value: "Bank" }, { ...returns.cell("account", 9), value: "Example Bank 1" }, { ...months[7].cell("fix", 8), value: "Pick how they are paid" },
      { sheet: END, cell: `B${PAY_TOTAL + 1}`, value: "The total doesn't match the pay. Check that everyone on the Aug sheet has a Paid by." },
    ],
  },
  {
    name: "two people with one name are told apart by staff number",
    set: [
      ...hire(14, 30_000, { name: "Same Name", no: "001" }), ...hire(15, 40_000, { name: "Same Name", no: "1" }), ...hire(16, 20_000, { no: "7" }), ...hire(17, 20_000, { no: "7" }),
      ...hire(18, 20_000, { name: "Twin" }), ...hire(19, 20_000, { name: "Twin" }), { sheet: P9, cell: "C4", value: "Same Name (1)" },
    ],
    expect: [
      { ...p9Cell("A. Basic pay", 0), value: 40_000 }, { ...p9Cell("A. Basic pay", 12), value: 480_000 }, { ...staff.cell("fix", 14), value: "" }, { ...staff.cell("fix", 15), value: "" },
      { ...staff.cell("fix", 17), value: "Staff no. is used twice" }, { ...staff.cell("fix", 19), value: "Listed twice? Add staff numbers" }, { ...months[0].cell("name", 15), value: "Same Name (1)" },
    ],
  },
  {
    name: "P9 figures show nobody's pay when the name is not on Staff",
    set: [{ sheet: P9, cell: "C4", value: "Same Name" }],
    expect: [{ ...p9Cell("D. Total gross pay", 12), value: 0 }, { ...p9Cell("O. PAYE", 12), value: 0 }, { sheet: P9, cell: "B6", value: "Pick a person from the list." }],
  },
  {
    name: "personal relief can stop in one month and leaves earlier months alone",
    set: [{ ...months[3].cell("claims", 10), value: "No" }],
    expect: [
      { ...months[1].cell("paye", 10), value: 5_845.85 }, { ...months[2].cell("paye", 10), value: 5_845.85 },
      { ...months[3].cell("paye", 10), value: 8_245.85 }, { ...months[4].cell("paye", 10), value: 8_245.85 }, { ...months[11].cell("claims", 10), value: "No" },
    ],
  },
  {
    name: "second-job staff get no personal relief",
    set: staff.type(1, { relief: "No" }),
    expect: [{ ...months[0].cell("paye", 1), value: 8_245.85 }],
  },
];

const slip = (n: number, row: number, col: string) => ({ sheet: "Payslips", cell: `${col}${3 + (n - 1) * 15 + row}` });
const janTeam = demoPay.slice(0, 3).map(calculatePay);
const add = (f: (e: ReturnType<typeof calculatePay>) => number, team = janTeam) => cents(team.reduce((t, e) => t + f(e), 0));
const demoChecks: ExcelCheck[] = [
  {
    name: "January: what to pay, the returns and the payslips agree with a separate sum",
    set: [{ sheet: END, cell: "C4", value: "January" }],
    expect: [
      { ...endCell("PAYE, to KRA"), value: add((e) => e.paye) },
      { ...endCell("Housing Levy, both shares, to KRA"), value: add((e) => e.housingLevy * 2) },
      { ...endCell("NITA levy, to KRA"), value: 150 },
      { ...endCell("NSSF, both shares"), value: add((e) => e.nssf * 2) },
      { ...endCell("SHIF, to SHA"), value: add((e) => e.shif) },
      { ...endCell("Net pay by bank"), value: cents(janTeam[0].net) },
      { ...endCell("Net pay by M-Pesa"), value: cents(janTeam[1].net + janTeam[2].net - 3_000) },
      // Everything paid out adds up to the pay and what the employer adds.
      { sheet: END, cell: `C${PAY_TOTAL}`, value: add((e) => e.employerCost) + 150 },
      { sheet: END, cell: `D${PAY_FIRST}`, value: 46_427 },
      { ...returns.cell("tier1", 1), value: 1_080 }, { ...returns.cell("tier2", 1), value: 10_920 },
      { ...slip(3, 1, "B"), value: "Chebet Example" }, { ...slip(3, 10, "C"), value: cents(janTeam[2].net) },
      { ...slip(4, 1, "B"), value: "" },
      { ...year.cell("net", 0), value: add((e) => e.net) - 3_000 }, { ...year.cell("on", 0), value: 3 },
    ],
  },
  {
    name: "February: the new employee joins the payslips and returns, and rates are not confirmed",
    set: [{ sheet: END, cell: "C4", value: "February" }],
    expect: [
      { ...slip(4, 1, "B"), value: "David Example" }, { ...slip(4, 10, "C"), value: cents(calculatePay(demoPay[3]).net) },
      { ...endCell("NITA levy, to KRA"), value: 200 },
      { sheet: "Feb", cell: "B3", value: "Check the Rates sheet for February before you pay, then set it to Yes." },
      { sheet: "Jan", cell: "B3", value: "" },
    ],
  },
  {
    name: "P9 figures for one person over the year",
    set: [{ sheet: P9, cell: "C4", value: "Achieng Example (001)" }],
    expect: [
      { ...p9Cell("A. Basic pay", 12), value: 85_000 * 12 }, { ...p9Cell("D. Total gross pay", 12), value: 1_200_000 },
      { ...p9Cell("E1. 30% of A", 0), value: 25_500 }, { ...p9Cell("E2. Pension paid", 0), value: 10_000 }, { ...p9Cell("J. Total deductions", 0), value: 14_250 },
      { ...p9Cell("K. Chargeable pay", 0), value: 85_750 }, { ...p9Cell("L. Tax charged", 0), value: 20_508.35 },
      { ...p9Cell("O. PAYE", 12), value: cents(janTeam[0].paye * 12) },
    ],
  },
];

export const payrollRegister: Template = {
  slug: "payroll-register",
  preview: ["Jan", END, "Payslips", "Returns", P9],
  checks,
  demoChecks,

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "Payroll register with payslips, 2027",
      what: "A year of pay for up to 50 staff: PAYE, NSSF, SHIF, Housing Levy, payslips and P9 figures.",
      steps: [
        "On the Setup sheet, type your business details.",
        "On the Staff sheet, add each person once, with the pay and regular deductions they start with.",
        "Open the month's sheet. Add overtime, bonuses, leave allowance, unpaid days and advances. Everything else is worked out.",
        "When someone's pay changes, or how you pay them, or they start or stop claiming personal relief with you, type it on the sheet of the month it starts. Later months follow, and earlier months stay as they were.",
        `On ${END}, pick the month to see what to pay KRA, NSSF, SHA and each person. Then print the Payslips sheet.`,
        "Each month, check the Rates sheet. A new rate goes in the month it starts, and later months follow.",
      ],
      sheets: [
        ["Setup", "Your business details and the year."],
        ["Staff", `Everyone you pay, and their starting pay. Room for ${STAFF}.`],
        ["Rates", "Every rate for every month, and when it was checked."],
        ["Jan to Dec", "One sheet for each month's pay."],
        [END, "What to pay, to whom and by when, for the month you pick."],
        ["Returns", "The month's figures for KRA, NSSF and SHA, person by person."],
        ["Payslips", "Three payslips on a page, for the month you pick."],
        ["Year", "Pay, deductions and total cost for each month."],
        [P9, "One person's year, in the order of KRA's P9 form."],
      ],
      notes: [
        `Rates checked on ${R.checkedOn}. Only January is marked as checked: NSSF limits normally change every February, and a law to change PAYE bands was expected in Parliament in 2027.`,
        "It is for staff who live in Kenya and are paid monthly in cash. It doesn't cover casual workers, non-residents, benefits such as a car or housing, disability exemptions, gratuity or lump sums.",
        "The Returns sheet follows the order of KRA's guide to its PAYE return, for typing or copying across. It is not KRA's own import file.",
        "Housing Levy is not charged on a bonus, leave allowance or other one-off pay, because KRA's notice of 15 August 2023 leaves out pay that isn't regular. That notice doesn't mention overtime, so overtime is charged. SHIF is charged on all of them.",
        "NSSF is not charged on leave allowance, because Legal Notice 80 of 2014 leaves it out. For overtime and bonuses that notice can be read both ways, so this file takes the higher reading and charges it. Ask your accountant which one to use. To leave them out, set their share to 0% on the Rates sheet, in the month it starts.",
        "The SHIF minimum of KES 300 is widely reported. Confirm it with SHA if you pay anyone less than about KES 11,000.",
        "Pay is private. Put a password on this file: File > Info > Protect Workbook > Encrypt with Password.",
      ],
      version,
      paid: true,
    });
    await setup.draw(wb, demo);
    const st = staff.draw(wb, { title: "Staff", hint: "One line for each person. The pay here is what they start with: later changes go on the month's own sheet.", data: demo ? demoStaff : undefined, freezeCol: 3 });
    say(st, "B3", `"Insurance and mortgage interest here only lower the tax. If you also take them from pay, add them under Loan, SACCO, HELB."`);
    await protect(st);

    const rates = addSheet(wb, "Rates", { widths: [3, 46, ...Array(12).fill(11)], landscape: true, freezeRow: 5, freezeCol: 2, tab: COLOR.muted });
    banner(rates, "Rates", `Checked on ${R.checkedOn}, for January 2027. Type a new rate in the month it starts: later months follow.`, 14);
    headers(rates, 4, 2, ["Item", ...TAB]);
    text(rates, `B${CHECKED}`, "Have you checked this month's rates?", { bold: true });
    RATE_ROWS.forEach((x) => { text(rates, `B${rateRow(x.key)}`, x.label).border = BOX; });
    text(rates, `B${STEP_FIRST - 1}`, "Worked out from the bands: the extra rate each one adds", { color: COLOR.muted });
    for (let m = 0; m < 12; m++) {
      const c = rateCol(m);
      input(rates, `${c}${CHECKED}`, m === 0 ? "Yes" : "No").alignment = { horizontal: "center" };
      for (const x of RATE_ROWS) {
        const cell = input(rates, `${c}${rateRow(x.key)}`, x.value, x.format);
        if (m > 0) cell.value = { formula: `${rateCol(m - 1)}${rateRow(x.key)}` } as never;
      }
      for (let i = 0; i < 5; i++) calc(rates, `${c}${STEP_FIRST + i}`, i === 0 ? `${c}${rateRow("rate0")}` : `${c}${rateRow(`rate${i}`)}-${c}${rateRow(`rate${i - 1}`)}`, FORMAT.percent, { color: COLOR.muted });
    }
    for (let i = 0; i < 5; i++) text(rates, `B${STEP_FIRST + i}`, `Band ${i + 1}`, { color: COLOR.muted });
    choose(rates, `C${CHECKED}:N${CHECKED}`, '"Yes,No"');
    await protect(rates);

    for (let m = 0; m < 12; m++) {
      const t = months[m];
      const ws = t.draw(wb, { title: `${MONTHS[m]} pay`, hint: "Yellow amounts carry on from the month before. Type over one to change it from this month.", freezeCol: 2 });
      say(ws, "B3", `IF(Rates!$${rateCol(m)}$${CHECKED}="Yes","","Check the Rates sheet for ${MONTHS[m]} before you pay, then set it to Yes.")`, { bold: true, color: COLOR.alert });
      const r = t.last + 1;
      text(ws, `B${r}`, "Total", { bold: true });
      t.cols.forEach((c, i) => { if (!c.hidden && c.format !== "@" && c.kind !== "pick" && c.kind !== "code" && c.key !== "days") calc(ws, `${column(2 + i)}${r}`, `SUM(${column(2 + i)}${t.first}:${column(2 + i)}${t.last})`, FORMAT.moneyOrBlank, { bold: true, soft: true }); });
      await protect(ws);
    }

    const end = addSheet(wb, END, { widths: [3, 40, 18, 18, 40, 3] });
    banner(end, END, "Pick a month. Payslips and Returns follow it too.", 6);
    text(end, "B4", "Month", { bold: true });
    input(end, "C4", "January");
    choose(end, "C4", quoted(MONTHS));
    text(end, "B5", "Month number", { color: COLOR.muted });
    calc(end, "C5", `MATCH(C4,{${MONTHS.map((x) => `"${x}"`).join(",")}},0)`, "0", { color: COLOR.muted });
    end.getRow(5).hidden = true;
    calc(end, "B6", `IF(INDEX(Rates!$C$${CHECKED}:$N$${CHECKED},1,C5)="Yes","","The rates for this month are not marked as checked. See the Rates sheet.")`, "@", { bold: true, color: COLOR.alert }).border = {};
    headers(end, 8, 2, ["What to pay", "Amount (KES)", "Pay by"]);
    payTo.forEach((p, i) => {
      const r = PAY_FIRST + i;
      text(end, `B${r}`, p.what).border = BOX;
      calc(end, `C${r}`, p.f);
      if (p.due) calc(end, `D${r}`, `DATE(${setup.ref("year")},$C$5+1,9)`, FORMAT.date);
    });
    text(end, `B${PAY_TOTAL}`, "Total", { bold: true });
    calc(end, `C${PAY_TOTAL}`, `SUM(C${PAY_FIRST}:C${PAY_TOTAL - 1})`, FORMAT.money, { bold: true, soft: true });
    calc(end, `B${PAY_TOTAL + 1}`, `IF(ABS(C${PAY_TOTAL}-${total("gross")}-${total("levy")}-${total("nssfOwn")}-C${PAY_FIRST + 2}+${total("advance")})<0.01,"","The total doesn't match the pay. Check that everyone on the "&LEFT($C$4,3)&" sheet has a Paid by.")`, "@", { bold: true, color: COLOR.alert }).border = {};
    text(end, `B${PAY_TOTAL + 3}`, "Dates are the 9th of the next month. Pay earlier if the 9th is not a working day.", { color: COLOR.muted });
    await protect(end);

    const rt = returns.draw(wb, { title: "Returns", hint: `The month picked on ${END}. Columns B to L follow KRA's guide to its PAYE return, sheet B.`, freezeCol: 3 });
    calc(rt, "B3", `"For "&'${END}'!$C$4&" "&${setup.ref("year")}&".  Employer: "&${setup.ref("name")}&", PIN "&${setup.ref("pin")}&", NSSF "&${setup.ref("nssf")}&", SHA "&${setup.ref("sha")}`, "@", { bold: true, color: COLOR.brand }).border = {};
    await protect(rt);

    // --- Payslips ---
    const ps = addSheet(wb, "Payslips", { widths: [3, 34, 15, 34, 15, 3, 44] });
    ps.pageSetup.fitToPage = false;
    ps.pageSetup.scale = 82;
    ps.pageSetup.printArea = `A3:F${2 + STAFF * 15}`;
    text(ps, "B1", "Payslips", { bold: true, size: 14, color: COLOR.brand });
    calc(ps, "G3", `IF(${total("on")}=0,"Nobody was paid in the month picked on ${END}.",${total("on")}&" payslips for "&'${END}'!$C$4&". Print pages 1 to "&ROUNDUP(${total("on")}/3,0)&".")`, "@", { bold: true, color: COLOR.brand }).border = {};
    ps.getCell("G3").alignment = { wrapText: true, vertical: "top" };
    for (let n = 1; n <= STAFF; n++) {
      const top = 3 + (n - 1) * 15;
      const on = `${total("on")}>=${n}`;
      const val = (key: string) => `INDEX(${returns.all(key)},MATCH(${n},${returns.all("slot")},0))`;
      const put = (row: number, col: string, f: string, o: { bold?: boolean; color?: string; format?: string } = {}) => {
        const cell = calc(ps, `${col}${top + row}`, `IF(${on},${f},"")`, o.format ?? "@", { bold: o.bold, color: o.color });
        cell.border = {};
        // Keeps the label off the amount beside it.
        if (col === "D") cell.alignment = { vertical: "middle", horizontal: "left", indent: 2 };
      };
      const pair = (row: number, left: [string, string], right: [string, string], bold = false) => {
        put(row, "B", `"${left[0]}"`, { bold }); put(row, "C", left[1], { format: FORMAT.money, bold });
        put(row, "D", `"${right[0]}"`, { bold }); put(row, "E", right[1], { format: FORMAT.money, bold });
      };
      put(0, "B", `${setup.ref("name")}&""`, { bold: true, color: COLOR.brand });
      put(0, "D", `"Payslip, "&'${END}'!$C$4&" "&${setup.ref("year")}`, { bold: true, color: COLOR.brand });
      put(1, "B", val("name"), { bold: true });
      put(1, "D", `"Staff no. "&${val("no")}&"   PIN "&${val("pin")}`);
      put(2, "B", '"Pay"', { color: COLOR.muted });
      put(2, "D", '"Deductions"', { color: COLOR.muted });
      pair(3, ["Basic pay", val("basic")], ["PAYE", val("paye")]);
      pair(4, ["Allowances", val("allow")], ["NSSF", val("nssfOwn")]);
      pair(5, ["Overtime", val("extra")], ["SHIF (Social Health Insurance)", val("shif")]);
      pair(6, ["Bonus", val("oneOff")], ["Affordable Housing Levy", val("levy")]);
      pair(7, ["Leave allowance", val("leave")], ["Pension and medical fund", `${val("pension")}+${val("medical")}`]);
      pair(8, ["Less unpaid days", `-${val("cut")}`], ["Loan, SACCO, HELB and advance", `${val("loans")}+${val("advance")}`]);
      pair(9, ["Gross pay", val("gross")], ["Total deductions", `${val("gross")}-${val("net")}`], true);
      put(10, "B", '"Net pay"', { bold: true, color: COLOR.brand });
      put(10, "C", val("net"), { bold: true, format: FORMAT.money, color: COLOR.brand });
      put(10, "D", `"Paid by "&${val("by")}&IF(${val("account")}="","",", "&${val("account")})`);
      put(11, "B", `"Your employer also paid NSSF KES "&TEXT(${val("nssfOwn")},"#,##0.00")&" and Housing Levy KES "&TEXT(${val("levy")},"#,##0.00")&"."`, { color: COLOR.muted });
      for (let c = 2; c <= 5; c++) ps.getCell(top + 12, c).border = { bottom: { style: "dashed", color: { argb: COLOR.line } } };
      if (n % 3 === 0) ps.getRow(top + 14).addPageBreak();
    }
    await protect(ps);

    await protect(await year.draw(wb, { title: "The year", hint: "Totals from each month's sheet. Nothing to type here.", start: `DATE(${setup.ref("year")},1,1)`, labelWidth: 46 }));

    const p9 = addSheet(wb, P9, { widths: [3, 14, ...p9Cols.map((c) => c[1])], landscape: true });
    banner(p9, P9, "Pick a person. The letters match KRA's P9 form.", 2 + p9Cols.length);
    text(p9, "B4", "Name", { bold: true });
    p9.mergeCells("C4:E4");
    input(p9, "C4", demo ? "Achieng Example (001)" : null);
    choose(p9, "C4", staff.all("label"));
    text(p9, "B5", "Line", { color: COLOR.muted });
    calc(p9, "C5", `IF(C4="",0,IFERROR(MATCH(C4,${staff.all("label")},0),0))`, "0", { color: COLOR.muted });
    p9.getRow(5).hidden = true;
    const who = (k: string) => `INDEX(${staff.all(k)},$C$5)&""`;
    calc(p9, "B6", `IF($C$5=0,"Pick a person from the list.","KRA PIN "&${who("pin")}&".  Employer: "&${setup.ref("name")}&", PIN "&${setup.ref("pin")}&".  Year "&${setup.ref("year")}&".")`, "@").border = {};
    headers(p9, P9_FIRST - 1, 2, ["Month", ...p9Cols.map((c) => c[0])]);
    MONTHS.forEach((name, m) => {
      const r = P9_FIRST + m;
      text(p9, `B${r}`, name).border = BOX;
      p9Cols.forEach(([, , f], i) => calc(p9, `${column(3 + i)}${r}`, f(m, r)));
    });
    text(p9, `B${P9_FIRST + 12}`, "Total", { bold: true });
    p9Cols.forEach((_, i) => { const c = column(3 + i); calc(p9, `${c}${P9_FIRST + 12}`, `SUM(${c}${P9_FIRST}:${c}${P9_FIRST + 11})`, FORMAT.money, { bold: true, soft: true }); });
    text(p9, `B${P9_FIRST + 14}`, "KRA's form has no column for cash allowances, overtime and bonuses. They are shown beside column A here, and are inside column D. Ask your accountant how you should show them.", { color: COLOR.muted });
    text(p9, `B${P9_FIRST + 15}`, "Columns B and C of the form are for benefits and housing, which this file doesn't cover.", { color: COLOR.muted });
    await protect(p9);

    await licenceSheet(wb, true);
    return wb;
  },
};
