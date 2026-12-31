// Clinic pack: visits and billing, SHA and insurance claims, supplies by expiry
// date, and monthly profit.
//
// Health records are sensitive, so the file asks for patient numbers and never
// for names or illnesses.
import {
  asOf, batchCols, categoryLines, changeNote, changesTable, costGroups, dateRules, drawExpiring, EXPENSES_HINT, expensesTable, expiringTable, fixCol, inMonth,
  NOT_PAID, notIn, PAID_BY, quoted, Report, say, Setup, startField, Table, todayField, workingCol, type Line, type ReportLine,
} from "./blocks";
import {
  COLOR, day, FORMAT, input, licenceSheet, newWorkbook, onlyDates, protect, startSheet, text, type ExcelCheck, type Template,
} from "./kit";

const SELF = "Patient pays";
const KINDS = 10;
const PAYERS = 12;
const PEOPLE = 12;

const setup = new Setup(
  [
    { key: "name", label: "Clinic name", demo: "Baraka Medical Centre" },
    startField(),
    todayField(day(2027, 2, 28)),
    { key: "alert", label: "Warn me this many days before expiry", value: 90, kind: "amount" },
  ],
  costGroups([
    "Salaries and wages", "Locum and doctors' fees", "NSSF and Housing Levy, employer", "Rent", "Electricity and water", "Laboratory sent out",
    "Medical waste collection", "Licences and permits", "Repairs and servicing", "Airtime and internet", "Cleaning", "Insurance", "M-Pesa and bank charges", "Loan interest", "Other running costs",
  ]),
  [
    { key: "kinds", label: "Kinds of service", rows: KINDS, names: ["Consultation", "Laboratory", "Procedures", "Medicines", "Mother and child", "Dental", "Other services"] },
    { key: "payers", label: "Who pays", rows: PAYERS, names: [SELF, "SHA"], demo: [SELF, "SHA", "Example Insurance", "Example Medical Cover"] },
    { key: "people", label: "Doctors and clinicians", rows: PEOPLE, names: [], demo: ["Dr Example", "CO Example", "Nurse Example"] },
  ],
  [
    "Type the first month as its first day, like 1/1/2027.",
    `Keep "${SELF}" as the first line under Who pays. Add your insurers under SHA.`,
  ],
);
const today = setup.ref("today");
const SELF_REF = setup.listItem("payers", 0);

const services: Table = new Table("Price list", 250, [
  { key: "name", label: "Service, test or medicine", width: 38, kind: "text" },
  { key: "kind", label: "Kind", width: 22, kind: "pick", list: setup.list("kinds") },
  { key: "cash", label: "First price when the patient pays", width: 17, kind: "money", note: changeNote },
  { key: "cover", label: "First price for SHA and insurers, if different", width: 20, kind: "money", note: changeNote },
  { key: "cashNow", label: "Patient's price today", width: 14, kind: "calc", f: (r) => priceToday(r, "cash") },
  { key: "coverNow", label: "SHA and insurers' price today", width: 16, kind: "calc", f: (r) => `IF(${services.at("name", r)}="",0,IF(${priceToday(r, "cover")}>0,${priceToday(r, "cover")},${services.at("cashNow", r)}))` },
  fixCol(() => services, (r) => [
    [`${services.at("name", r)}=""`, "Add the name"],
    [`COUNTIF(${services.all("name")},${services.at("name", r)})>1`, "This is listed twice"],
    [notIn(setup.list("kinds"), services.at("kind", r)), "Pick the kind"],
    [`AND(${services.at("cash", r)}="",${services.at("cover", r)}="")`, "Add a price"],
  ]),
]);

const changes = changesTable(setup, {
  label: "Service, test or medicine", list: () => services.all("name"), from: "Price list",
  values: [{ key: "cash", label: "New price when the patient pays", kind: "money" }, { key: "cover", label: "New price for SHA and insurers", kind: "money" }],
});
function priceToday(r: number, key: string): string { return `IF(${services.at("name", r)}="",0,${asOf(changes, key, services.at("name", r), today, `N(${services.at(key, r)})`)})`; }

const service = (r: number, key: string) => `IF(${visits.at("pos", r)}=0,0,INDEX(${services.all(key)},MAX(1,${visits.at("pos", r)})))`;
/** A price as it was on the day of the visit. */
const priceThen = (key: string) => workingCol(key, (r) => `IF(${visits.at("pos", r)}=0,0,${asOf(changes, key, visits.at("service", r), visits.at("date", r), service(r, key))})`);
const paidHow = (r: number) => `AND(${visits.at("how", r)}<>"",${visits.at("how", r)}<>"${NOT_PAID}")`;
const visits: Table = new Table("Visits", 3_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "patient", label: "Patient no. (not the name)", width: 15, kind: "code" },
  { key: "service", label: "Service", width: 36, kind: "pick", list: services.all("name"), help: "Add it on the Price list sheet first." },
  { key: "qty", label: "How many", width: 9, kind: "count" },
  { key: "by", label: "Seen by", width: 20, kind: "pick", list: setup.list("people") },
  { key: "payer", label: "Who pays", width: 22, kind: "pick", list: setup.list("payers"), help: "Add the insurer on the Setup sheet first." },
  { key: "price", label: "Price, only if different", width: 13, kind: "money" },
  { key: "got", label: "Patient paid that day, if not all", width: 13, kind: "money" },
  { key: "how", label: "Patient paid by", width: 14, kind: "pick", list: quoted([...PAID_BY, NOT_PAID]) },
  { key: "claim", label: "Claim no.", width: 14, kind: "code" },
  {
    key: "amount", label: "Bill (KES)", width: 13, kind: "calc", bold: true,
    f: (r) => `IF(OR(${visits.at("pos", r)}=0,${visits.at("qty", r)}=""),0,ROUND(${visits.at("qty", r)}*IF(${visits.at("price", r)}<>"",${visits.at("price", r)},IF(AND(${visits.at("payer", r)}<>${SELF_REF},${visits.at("cover", r)}>0),${visits.at("cover", r)},${visits.at("cash", r)})),2))`,
  },
  // A patient who pays in full needs no amount typed: the way they paid is enough.
  { key: "paid", label: "Paid by the patient that day", width: 13, kind: "calc", f: (r) => `IF(${visits.at("got", r)}<>"",${visits.at("got", r)}+0,IF(AND(${visits.at("payer", r)}=${SELF_REF},${paidHow(r)}),${visits.at("amount", r)},0))` },
  // What a patient pays later clears their oldest visit first, by date and then by line, among the visits with the same payer.
  {
    key: "later", label: "Patient paid later", width: 13, kind: "calc",
    f: (r) => {
      const same = (part: (key: string) => string) => `${part("short")},${part("patient")},${visits.at("patient", r)},${part("payer")},${visits.at("payer", r)},${part("when")}`;
      return `IF(${visits.at("given", r)}=0,0,MAX(0,MIN(${visits.at("short", r)},${visits.at("given", r)}-SUMIFS(${same((k) => visits.all(k))},"<"&${visits.at("when", r)})-SUMIFS(${same((k) => visits.above(k, r))},${visits.at("when", r)}))))`;
    },
  },
  { key: "owed", label: "Still to be paid", width: 13, kind: "calc", f: (r) => `${visits.at("amount", r)}-${visits.at("paid", r)}-${visits.at("later", r)}` },
  fixCol(() => visits, (r) => [
    ...dateRules(setup, visits, r),
    [`${visits.at("service", r)}=""`, "Pick the service"],
    [`${visits.at("pos", r)}=0`, "Service is not on the Price list"],
    [`${visits.at("qty", r)}=""`, "Add how many"],
    [notIn(setup.list("payers"), visits.at("payer", r)), "Pick who pays"],
    [`${visits.at("amount", r)}=0`, "Add a price"],
    [`${visits.at("paid", r)}>${visits.at("amount", r)}`, "Paid more than the bill"],
    [`AND(OR(${visits.at("payer", r)}=${SELF_REF},${visits.at("got", r)}<>""),${visits.at("how", r)}="")`, "Pick how the patient paid"],
    [`AND(${visits.at("payer", r)}=${SELF_REF},${visits.at("amount", r)}>${visits.at("paid", r)},${visits.at("patient", r)}="")`, "Add the patient number"],
    [`AND(${visits.at("claim", r)}<>"",${notIn(claims.all("no"), visits.at("claim", r))})`, "Claim no. is not on Claims"],
    [`AND(${visits.at("claim", r)}<>"",${visits.at("payer", r)}=${SELF_REF})`, "Patient pays, so no claim"],
  ], 30),
  workingCol("pos", (r) => `IF(${visits.at("service", r)}="",0,IFERROR(MATCH(${visits.at("service", r)},${services.all("name")},0),0))`),
  priceThen("cash"),
  priceThen("cover"),
  // What was left unpaid on the day, and all this patient paid later towards visits with the same payer.
  workingCol("short", (r) => `IF(OR(${visits.at("patient", r)}="",${visits.at("payer", r)}=""),0,MAX(0,${visits.at("amount", r)}-${visits.at("paid", r)}))`),
  workingCol("given", (r) => `IF(${visits.at("short", r)}=0,0,SUMIFS(${paidLater.all("amount")},${paidLater.all("patient")},${visits.at("patient", r)},${paidLater.all("who")},${visits.at("payer", r)}))`),
  workingCol("when", (r) => `N(${visits.at("date", r)})`),
  { ...workingCol("kind", (r) => `IF(${visits.at("pos", r)}=0,"",${service(r, "kind")}&"")`), format: "@" },
]);

const owedBy = (r: number, payer: string) => `SUMIFS(${visits.all("short")},${visits.all("patient")},${paidLater.at("patient", r)},${visits.all("payer")},${payer})`;
const overpaid = (r: number) => `SUMIFS(${paidLater.upTo("amount", r)},${paidLater.upTo("patient", r)},${paidLater.at("patient", r)},${paidLater.upTo("who", r)},${paidLater.at("who", r)})>${owedBy(r, paidLater.at("who", r))}`;
const paidLater: Table = new Table("Paid later", 1_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "patient", label: "Patient no.", width: 15, kind: "code" },
  { key: "payer", label: "If SHA or an insurer pays for that visit, which one", width: 24, kind: "pick", list: setup.list("payers"), help: "Leave it empty when the patient pays the whole bill." },
  { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
  { key: "paid", label: "Paid by", width: 14, kind: "pick", list: quoted(PAID_BY) },
  { key: "ref", label: "M-Pesa code or reference", width: 24, kind: "code" },
  fixCol(() => paidLater, (r) => [
    ...dateRules(setup, paidLater, r),
    [notIn(visits.all("patient"), paidLater.at("patient", r)), "Patient no. is not on Visits"],
    [`AND(${paidLater.at("payer", r)}<>"",${notIn(setup.list("payers"), paidLater.at("payer", r))})`, "Pick a payer from Setup"],
    [`${paidLater.at("amount", r)}=""`, "Add the amount"],
    [`${paidLater.at("paid", r)}=""`, "Pick how it was paid"],
    [`AND(${paidLater.at("payer", r)}="",${overpaid(r)},${owedBy(r, `"<>"&${SELF_REF}`)}>0)`, "Insured visit? Pick who pays"],
    [overpaid(r), "More than this patient owed"],
  ], 30),
  { ...workingCol("who", (r) => `IF(${paidLater.at("payer", r)}="",${SELF_REF},${paidLater.at("payer", r)})&""`), format: "@" },
]);

// Each answer is a line with its own date, because SHA and insurers often pay a claim in parts.
const PAID = "Paid";
const REJECTED = "Rejected";
const answers: Table = new Table("Claim answers", 1_200, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "claim", label: "Claim no.", width: 15, kind: "pick", list: () => claims.all("no"), help: "Add the claim on the Claims sheet first." },
  { key: "what", label: "What they did", width: 14, kind: "pick", list: quoted([PAID, REJECTED]) },
  { key: "amount", label: "Amount (KES)", width: 15, kind: "money" },
  { key: "ref", label: "Bank or M-Pesa reference", width: 24, kind: "code" },
  fixCol(() => answers, (r) => [
    ...dateRules(setup, answers, r),
    [notIn(claims.all("no"), answers.at("claim", r)), "Claim no. is not on Claims"],
    [`${answers.at("what", r)}=""`, "Paid or rejected?"],
    [`${answers.at("amount", r)}=""`, "Add the amount"],
    [`${answers.at("date", r)}<${claims.find(answers.at("claim", r), "no", "sent")}`, "Before the claim was sent"],
  ], 30),
]);
const answered = (r: number, what: string) => `IF(${claims.at("no", r)}="",0,SUMIFS(${answers.all("amount")},${answers.all("claim")},${claims.at("no", r)},${answers.all("what")},"${what}"))`;

const claims: Table = new Table("Claims", 600, [
  { key: "no", label: "Claim no.", width: 15, kind: "code" },
  { key: "payer", label: "Sent to", width: 24, kind: "pick", list: setup.list("payers") },
  { key: "sent", label: "Sent on", width: 14, kind: "date" },
  { key: "claimed", label: "Claimed (from Visits)", width: 14, kind: "calc", bold: true, f: (r) => `IF(${claims.at("no", r)}="",0,SUMIFS(${visits.all("owed")},${visits.all("claim")},${claims.at("no", r)},${visits.all("payer")},IF(${claims.at("payer", r)}="","-",${claims.at("payer", r)})))` },
  { key: "got", label: "Paid to you", width: 14, kind: "calc", f: (r) => answered(r, PAID) },
  { key: "rejected", label: "Rejected", width: 14, kind: "calc", f: (r) => answered(r, REJECTED) },
  { key: "waiting", label: "Still waiting", width: 14, kind: "calc", bold: true, f: (r) => `${claims.at("claimed", r)}-${claims.at("got", r)}-${claims.at("rejected", r)}` },
  { key: "days", label: "Days waiting", width: 10, kind: "calc", format: FORMAT.count, f: (r) => `IF(OR(${claims.at("waiting", r)}<=0,${claims.at("sent", r)}=""),0,MAX(0,${today}-${claims.at("sent", r)}))` },
  { key: "note", label: "Watch", width: 16, kind: "calc", format: "@", warn: true, f: (r) => `IF(${claims.at("days", r)}>60,"Follow up now","")` },
  fixCol(() => claims, (r) => [
    [`${claims.at("no", r)}=""`, "Add the claim number"],
    [`COUNTIF(${claims.all("no")},${claims.at("no", r)})>1`, "Claim number used twice"],
    [`OR(${claims.at("payer", r)}=${SELF_REF},${notIn(setup.list("payers"), claims.at("payer", r))})`, "Pick who it was sent to"],
    [`${claims.at("claimed", r)}=0`, "No visits have this claim no."],
    [`${claims.at("sent", r)}=""`, "Add the date you sent it"],
    [`${claims.at("waiting", r)}<0`, "Answers are more than you claimed"],
  ], 34),
]);

const owedToYou: Table = new Table("Owed to you", PAYERS, [
  { key: "payer", label: "Who pays", width: 26, kind: "calc", format: "@", f: (r) => setup.listName("payers", r - 5) },
  ...([
    ["billed", "Billed, less what patients paid", (r: number) => `SUMIFS(${visits.all("owed")},${visits.all("payer")},${owedToYou.at("payer", r)})`],
    ["unclaimed", "Not claimed yet", (r: number) => `${owedToYou.at("billed", r)}-SUMIFS(${claims.all("claimed")},${claims.all("payer")},${owedToYou.at("payer", r)})`],
    ["d30", "Claimed: waiting 0 to 30 days", (r: number) => waiting(r, `,${claims.all("days")},"<=30"`)],
    ["d60", "31 to 60 days", (r: number) => waiting(r, `,${claims.all("days")},">30",${claims.all("days")},"<=60"`)],
    ["d90", "61 to 90 days", (r: number) => waiting(r, `,${claims.all("days")},">60",${claims.all("days")},"<=90"`)],
    ["over", "Over 90 days", (r: number) => waiting(r, `,${claims.all("days")},">90"`)],
    ["got", "Paid to you", (r: number) => `SUMIFS(${claims.all("got")},${claims.all("payer")},${owedToYou.at("payer", r)})`],
    ["rejected", "Rejected", (r: number) => `SUMIFS(${claims.all("rejected")},${claims.all("payer")},${owedToYou.at("payer", r)})`],
  ] as const).map(([key, label, f]) => ({ key, label, width: 15, kind: "calc" as const, f: (r: number) => `IF(${owedToYou.at("payer", r)}="",0,${f(r)})` })),
  { key: "share", label: "Rejected out of what they answered", width: 15, kind: "calc", format: "0.0%;-0.0%;", f: (r) => `IF(${owedToYou.at("got", r)}+${owedToYou.at("rejected", r)}=0,0,${owedToYou.at("rejected", r)}/(${owedToYou.at("got", r)}+${owedToYou.at("rejected", r)}))` },
]);
function waiting(r: number, days: string): string { return `SUMIFS(${claims.all("waiting")},${claims.all("payer")},${owedToYou.at("payer", r)}${days})`; }

const WHO = "Clinicians";
const clinicians: Table = new Table(WHO, PEOPLE, [
  { key: "name", label: "Doctor or clinician", width: 28, kind: "calc", format: "@", f: (r) => setup.listName("people", r - 8) },
  { key: "lines", label: "Services given", width: 16, kind: "calc", format: FORMAT.count, f: (r) => `IF(${clinicians.at("name", r)}="",0,COUNTIFS(${visits.all("by")},${clinicians.at("name", r)}${between()}))` },
  { key: "amount", label: "Billed (KES)", width: 16, kind: "calc", bold: true, f: (r) => `IF(${clinicians.at("name", r)}="",0,SUMIFS(${visits.all("amount")},${visits.all("by")},${clinicians.at("name", r)}${between()}))` },
  { key: "share", label: "Their share", width: 14, kind: "count", format: "0%" },
  { key: "due", label: "Share to pay (KES)", width: 18, kind: "calc", bold: true, f: (r) => `ROUND(${clinicians.at("amount", r)}*${clinicians.at("share", r)},2)` },
], 8);
function between(): string { return `,${visits.all("date")},">="&${WHO}!$C$4,${visits.all("date")},"<="&${WHO}!$C$5`; }

const BROUGHT = ["Bought", "Already had it"];
const supplies: Table = new Table("Supplies", 200, [
  { key: "name", label: "Medicine or supply", width: 36, kind: "text" },
  { key: "unit", label: "Counted in", width: 13, kind: "text" },
  { key: "reorder", label: "Order when down to", width: 13, kind: "count" },
  { key: "came", label: "Came in", width: 12, kind: "calc", format: FORMAT.count, f: (r) => `IF(${supplies.at("name", r)}="",0,SUMIFS(${moves.all("units")},${moves.all("item")},${supplies.at("name", r)}))` },
  { key: "used", label: "Used", width: 12, kind: "calc", format: FORMAT.count, f: (r) => `IF(${supplies.at("name", r)}="",0,SUMIFS(${moves.all("qty")},${moves.all("item")},${supplies.at("name", r)},${moves.all("what")},"Used"))` },
  { key: "lost", label: "Expired or lost", width: 12, kind: "calc", format: FORMAT.count, f: (r) => `IF(${supplies.at("name", r)}="",0,SUMIFS(${moves.all("qty")},${moves.all("item")},${supplies.at("name", r)},${moves.all("what")},"Expired or lost"))` },
  { key: "left", label: "In stock", width: 12, kind: "calc", format: FORMAT.count, bold: true, f: (r) => `${supplies.at("came", r)}-${supplies.at("used", r)}-${supplies.at("lost", r)}` },
  { key: "order", label: "Order", width: 14, kind: "calc", format: "@", warn: true, f: (r) => `IF(${supplies.at("name", r)}="","",IF(${supplies.at("left", r)}<=0,"Out of stock",IF(AND(${supplies.at("reorder", r)}<>"",${supplies.at("left", r)}<=${supplies.at("reorder", r)}),"Order now","")))` },
  fixCol(() => supplies, (r) => [
    [`${supplies.at("name", r)}=""`, "Add the name"],
    [`COUNTIF(${supplies.all("name")},${supplies.at("name", r)})>1`, "This is listed twice"],
  ]),
]);
const batches = batchCols(() => moves, {
  all: (r) => `(${moves.at("came", r)}-${moves.at("leftNow", r)})`,
  before: (r, day) => `SUMIFS(${moves.all("out")},${moves.all("item")},${moves.at("item", r)},${moves.all("when")},"<"&${day},${moves.all("when")},">0")`,
}, today, setup.ref("alert"));
const isIn = (r: number) => `OR(${BROUGHT.map((b) => `${moves.at("what", r)}="${b}"`).join(",")})`;
const ofItem = (r: number, key: string) => `IF(${moves.at("item", r)}="",0,${supplies.find(moves.at("item", r), "name", key)})`;
const moves: Table = new Table("Stock moves", 2_000, [
  { key: "date", label: "Date", width: 14, kind: "date" },
  { key: "item", label: "Medicine or supply", width: 36, kind: "pick", list: supplies.all("name"), help: "Add it on the Supplies sheet first." },
  { key: "what", label: "What happened", width: 17, kind: "pick", list: quoted([...BROUGHT, "Used", "Expired or lost"]) },
  { key: "qty", label: "How many", width: 10, kind: "count" },
  { key: "cost", label: "Cost of all (KES)", width: 14, kind: "money" },
  { key: "batch", label: "Batch no.", width: 13, kind: "code" },
  { key: "expiry", label: "Expiry date", width: 14, kind: "date" },
  { key: "etims", label: "eTIMS invoice no.", width: 17, kind: "code" },
  { key: "paid", label: "Paid by", width: 14, kind: "pick", list: quoted([...PAID_BY, NOT_PAID]) },
  batches.remain,
  fixCol(() => moves, (r) => [
    ...dateRules(setup, moves, r),
    [notIn(supplies.all("name"), moves.at("item", r)), "Pick an item from Supplies"],
    [`${moves.at("what", r)}=""`, "Pick what happened"],
    [`${moves.at("qty", r)}=""`, "Add how many"],
    [`AND(${isIn(r)},${moves.at("expiry", r)}="")`, "Add the expiry date"],
    [`AND(${moves.at("what", r)}="Bought",${moves.at("cost", r)}="")`, "Add the cost"],
    [`AND(${moves.at("what", r)}="Bought",${moves.at("paid", r)}="")`, "Pick how it was paid"],
    [`${moves.at("leftNow", r)}<0`, "More left than came in"],
    ...batches.rules(r),
  ], 34),
  workingCol("units", (r) => `IF(${isIn(r)},N(${moves.at("qty", r)}),0)`),
  workingCol("out", (r) => `IF(OR(${moves.at("what", r)}="Used",${moves.at("what", r)}="Expired or lost"),N(${moves.at("qty", r)}),0)`),
  workingCol("each", (r) => `IF(${moves.at("units", r)}=0,0,N(${moves.at("cost", r)})/${moves.at("units", r)})`),
  workingCol("came", (r) => ofItem(r, "came")),
  workingCol("leftNow", (r) => ofItem(r, "left")),
  ...batches.hidden,
]);
const expiring = expiringTable(() => moves, today, "Put aside and record as Expired or lost");
const expenses = expensesTable(setup);

const pl: Report = new Report("Profit and loss", [
  { heading: "Income, billed" },
  ...Array.from({ length: KINDS }, (_, i): ReportLine => {
    const k = setup.listItem("kinds", i);
    return { key: `kind${i}`, label: "", labelRef: k, f: (m) => `IF(OR(${k}="",${setup.listRepeats("kinds", i)}),0,SUMIFS(${visits.all("amount")},${visits.all("kind")},${k},${inMonth(visits, m)}))` };
  }),
  { key: "rejected", label: "Less claims rejected", f: (m) => `-SUMIFS(${answers.all("amount")},${answers.all("what")},"${REJECTED}",${inMonth(answers, m)})` },
  { key: "income", label: "Total income", strong: true, f: (m) => pl.sum("kind0", "rejected", m) },
  { heading: "Costs" },
  { key: "supplies", label: "Medicines and supplies bought", f: (m) => `SUMIFS(${moves.all("cost")},${moves.all("what")},"Bought",${inMonth(moves, m)})` },
  ...categoryLines(setup, "running", expenses),
  { key: "costs", label: "Total costs", strong: true, f: (m) => pl.sum("supplies", "running17", m) },
  { key: "net", label: "Profit before tax", strong: true, f: (m) => `${pl.ref("income", m)}-${pl.ref("costs", m)}` },
  { heading: "Money that came in" },
  { key: "patients", label: "From patients", f: (m) => `SUMIFS(${visits.all("paid")},${inMonth(visits, m)})+SUMIFS(${paidLater.all("amount")},${inMonth(paidLater, m)})` },
  { key: "payers", label: "From SHA and insurers", f: (m) => `SUMIFS(${answers.all("amount")},${answers.all("what")},"${PAID}",${inMonth(answers, m)})` },
  { heading: "Not in the profit" },
  ...categoryLines(setup, "other", expenses),
]);

// --- Demo and checks ------------------------------------------------------------------------
const jan = (n: number) => day(2027, 1, n);
const feb = (n: number) => day(2027, 2, n);
const DR = "Dr Example";
const CO = "CO Example";
const INS = "Example Insurance";
const demo = {
  services: [
    { name: "Consultation, clinical officer", kind: "Consultation", cash: 500, cover: 600 },
    { name: "Consultation, doctor", kind: "Consultation", cash: 1_500, cover: 1_800 },
    { name: "Malaria test", kind: "Laboratory", cash: 200 },
    { name: "Full blood count", kind: "Laboratory", cash: 800, cover: 950 },
    { name: "Wound dressing", kind: "Procedures", cash: 700 },
    { name: "Antenatal visit", kind: "Mother and child", cash: 600, cover: 900 },
    { name: "Medicines, per item", kind: "Medicines", cash: 300 },
  ] as Line[],
  changes: [{ date: feb(8), item: "Consultation, doctor", cash: 1_600, cover: 1_900 }] as Line[],
  paidLater: [{ date: feb(6), patient: "P-0005", amount: 400, paid: "M-Pesa", ref: "TBF2EXAMPL" }] as Line[],
  visits: [
    { date: jan(6), patient: "P-0001", service: "Consultation, clinical officer", qty: 1, by: CO, payer: SELF, how: "Cash" },
    { date: jan(6), patient: "P-0001", service: "Malaria test", qty: 1, by: CO, payer: SELF, how: "Cash" },
    { date: jan(8), patient: "P-0002", service: "Consultation, doctor", qty: 1, by: DR, payer: INS, got: 200, how: "M-Pesa", claim: "INS-01" },
    { date: jan(8), patient: "P-0002", service: "Full blood count", qty: 1, by: DR, payer: INS, claim: "INS-01" },
    { date: jan(13), patient: "P-0003", service: "Antenatal visit", qty: 1, by: "Nurse Example", payer: "SHA", claim: "SHA-01" },
    { date: jan(20), patient: "P-0004", service: "Antenatal visit", qty: 1, by: "Nurse Example", payer: "SHA", claim: "SHA-01" },
    { date: jan(27), patient: "P-0005", service: "Wound dressing", qty: 2, by: CO, payer: SELF, got: 1_000, how: "M-Pesa" },
    { date: feb(3), patient: "P-0006", service: "Consultation, doctor", qty: 1, by: DR, payer: SELF, how: "Card" },
    { date: feb(3), patient: "P-0006", service: "Medicines, per item", qty: 3, by: DR, payer: SELF, how: "Card" },
    { date: feb(9), patient: "P-0002", service: "Consultation, doctor", qty: 1, by: DR, payer: INS, claim: "INS-02" },
    { date: feb(16), patient: "P-0007", service: "Antenatal visit", qty: 1, by: "Nurse Example", payer: "SHA" },
    { date: feb(23), patient: "P-0008", service: "Consultation, clinical officer", qty: 1, by: CO, payer: "Example Medical Cover" },
  ] as Line[],
  claims: [
    { no: "INS-01", payer: INS, sent: jan(15) },
    { no: "SHA-01", payer: "SHA", sent: jan(22) },
    { no: "INS-02", payer: INS, sent: feb(12) },
  ] as Line[],
  answers: [
    { date: feb(20), claim: "INS-01", what: PAID, amount: 2_250, ref: "EXAMPLE-BANK-01" },
    { date: feb(24), claim: "INS-01", what: REJECTED, amount: 300 },
  ] as Line[],
  supplies: [
    { name: "Malaria test kits", unit: "test", reorder: 25 },
    { name: "Gloves, medium", unit: "pair", reorder: 100 },
    { name: "Gauze rolls", unit: "roll", reorder: 10 },
    { name: "Paracetamol 500 mg", unit: "tablet", reorder: 200 },
  ] as Line[],
  moves: [
    { date: jan(1), item: "Malaria test kits", what: "Already had it", qty: 30, cost: 2_400, batch: "MT11", expiry: day(2027, 3, 20) },
    { date: jan(1), item: "Gloves, medium", what: "Already had it", qty: 150, cost: 1_800, batch: "GL02", expiry: day(2029, 5, 31) },
    { date: jan(11), item: "Malaria test kits", what: "Bought", qty: 25, cost: 2_125, batch: "MT19", expiry: day(2028, 7, 31), etims: "0040071220", paid: "M-Pesa" },
    { date: jan(11), item: "Paracetamol 500 mg", what: "Bought", qty: 500, cost: 650, batch: "PC23", expiry: day(2028, 9, 30), etims: "0040071220", paid: "M-Pesa" },
    { date: jan(11), item: "Gauze rolls", what: "Bought", qty: 24, cost: 1_920, batch: "GZ07", expiry: day(2027, 2, 20), etims: "0040071220", paid: "M-Pesa" },
    { date: jan(31), item: "Malaria test kits", what: "Used", qty: 18 },
    { date: jan(31), item: "Gloves, medium", what: "Used", qty: 60 },
    { date: feb(27), item: "Gauze rolls", what: "Used", qty: 9 },
    { date: feb(28), item: "Paracetamol 500 mg", what: "Used", qty: 180 },
  ] as Line[],
  expenses: [
    { date: jan(5), to: "Landlord", what: "January rent", cat: "Rent", etims: "0040020011", amount: 1_500, paid: "Bank" },
    { date: jan(31), to: "Waste company", what: "January collection", cat: "Medical waste collection", etims: "0040071404", amount: 600, paid: "M-Pesa" },
    { date: feb(5), to: "Landlord", what: "February rent", cat: "Rent", etims: "0040020042", amount: 1_500, paid: "Bank" },
  ] as Line[],
};

const checks: ExcelCheck[] = [
  {
    name: "prices by payer, part payments, and what is still owed",
    set: [
      { ...setup.cell("today"), value: "2027-04-30" },
      { ...setup.listCell("payers", 2), value: "Cover Co" }, { ...setup.listCell("people", 0), value: "Dr A" },
      ...services.type(1, { name: "Consultation", kind: "Consultation", cash: 500, cover: 700 }),
      ...services.type(2, { name: "Test", kind: "Laboratory", cash: 200 }),
      ...visits.type(1, { date: "2027-01-05", patient: "1", service: "Consultation", qty: 1, by: "Dr A", payer: SELF, how: "Cash" }),
      ...visits.type(2, { date: "2027-01-05", patient: "2", service: "Consultation", qty: 1, by: "Dr A", payer: "SHA", got: 100, how: "M-Pesa", claim: "C1" }),
      ...visits.type(3, { date: "2027-01-06", patient: "2", service: "Test", qty: 2, by: "Dr A", payer: "SHA", claim: "C1" }),
      ...visits.type(4, { date: "2027-01-07", patient: "3", service: "Test", qty: 1, payer: SELF, how: NOT_PAID }),
      ...visits.type(5, { date: "2027-01-08", patient: "4", service: "Test", qty: 1, payer: "Cover Co", price: 250 }),
      ...visits.type(visits.rows, { date: "2027-12-31", patient: "5", service: "Test", qty: 1, payer: SELF, how: "Card" }),
      ...claims.type(1, { no: "C1", payer: "SHA", sent: "2027-01-20" }),
    ],
    expect: [
      { ...visits.cell("paid", 1), value: 500 }, { ...visits.cell("owed", 2), value: 600 }, { ...visits.cell("amount", 3), value: 400 },
      { ...visits.cell("owed", 4), value: 200 }, { ...visits.cell("amount", 5), value: 250 }, { ...visits.cell("fix", 1), value: "" },
      { ...claims.cell("claimed", 1), value: 1_000 }, { ...claims.cell("days", 1), value: 100 }, { ...claims.cell("note", 1), value: "Follow up now" },
      { ...owedToYou.cell("over", 2), value: 1_000 }, { ...owedToYou.cell("unclaimed", 2), value: 0 }, { ...owedToYou.cell("unclaimed", 3), value: 250 }, { ...owedToYou.cell("unclaimed", 1), value: 200 },
      { ...pl.cell("kind0", 0), value: 1_200 }, { ...pl.cell("kind1", 0), value: 850 }, { ...pl.cell("kind1", 11), value: 200 },
      { ...clinicians.cell("amount", 1), value: 1_600 },
    ],
  },
  {
    name: "a claim paid in two parts counts each one in its own month",
    set: [...answers.type(1, { date: "2027-02-10", claim: "C1", what: PAID, amount: 400 }), ...answers.type(answers.rows, { date: "2027-03-10", claim: "C1", what: PAID, amount: 300 })],
    expect: [
      { ...claims.cell("got", 1), value: 700 }, { ...claims.cell("waiting", 1), value: 300 }, { ...owedToYou.cell("over", 2), value: 300 },
      { ...pl.cell("payers", 0), value: 0 }, { ...pl.cell("payers", 1), value: 400 }, { ...pl.cell("payers", 2), value: 300 }, { ...answers.cell("fix", 1), value: "" },
    ],
  },
  {
    name: "a claim part rejected in a later month, and mistakes are caught",
    set: [
      ...answers.type(2, { date: "2027-04-02", claim: "C1", what: REJECTED, amount: 140 }),
      ...answers.type(3, { date: "2027-01-19", claim: "C1", what: REJECTED, amount: 0 }), ...answers.type(4, { date: "2027-04-02", claim: "C8", what: PAID, amount: 0 }),
      ...claims.type(2, { no: "C2", payer: "SHA", sent: "2027-02-01" }),
      ...visits.type(6, { date: "2027-02-01", patient: "6", service: "Test", qty: 1, payer: "SHA", claim: "C9" }),
      ...visits.type(7, { date: "2027-02-01", patient: "6", service: "Test", qty: 1, payer: SELF }),
    ],
    expect: [
      { ...claims.cell("waiting", 1), value: 160 }, { ...pl.cell("payers", 3), value: 0 }, { ...pl.cell("rejected", 2), value: 0 }, { ...pl.cell("rejected", 3), value: -140 },
      { ...answers.cell("fix", 3), value: "Before the claim was sent" }, { ...answers.cell("fix", 4), value: "Claim no. is not on Claims" },
      { ...claims.cell("fix", 2), value: "No visits have this claim no." },
      { ...visits.cell("fix", 6), value: "Claim no. is not on Claims" }, { ...visits.cell("fix", 7), value: "Pick how the patient paid" },
      { ...owedToYou.cell("share", 2), value: 0.166_666_7 }, // 140 of 840
    ],
  },
  {
    name: "supplies use the earliest expiry first",
    set: [
      ...supplies.type(1, { name: "Gloves", reorder: 12 }),
      ...moves.type(1, { date: "2027-01-02", item: "Gloves", what: "Bought", qty: 20, cost: 200, batch: "LATE", expiry: "2028-12-31", paid: "Cash" }),
      ...moves.type(2, { date: "2027-01-03", item: "Gloves", what: "Bought", qty: 10, cost: 150, batch: "SOON", expiry: "2027-05-10", paid: "Cash" }),
      ...moves.type(3, { date: "2027-01-09", item: "Gloves", what: "Used", qty: 6 }),
    ],
    expect: [
      { ...supplies.cell("left", 1), value: 24 }, { ...moves.cell("remain", 1), value: 20 }, { ...moves.cell("remain", 2), value: 4 },
      { ...expiring.cell("batch", 1), value: "SOON" }, { ...expiring.cell("days", 1), value: 10 }, { ...expiring.cell("value", 1), value: 60 }, { ...expiring.cell("item", 2), value: "" },
      { ...pl.cell("supplies", 0), value: 350 },
    ],
  },
  {
    name: "a batch that came later can't have been used earlier",
    set: [
      ...supplies.type(2, { name: "Gauze" }),
      ...moves.type(4, { date: "2027-01-01", item: "Gauze", what: "Bought", qty: 10, cost: 100, batch: "G1", expiry: "2027-12-31", paid: "Cash" }),
      ...moves.type(5, { date: "2027-01-02", item: "Gauze", what: "Used", qty: 10 }),
      ...moves.type(moves.rows, { date: "2027-02-01", item: "Gauze", what: "Bought", qty: 10, cost: 100, batch: "G2", expiry: "2027-06-30", paid: "Cash" }),
    ],
    expect: [
      { ...moves.cell("remain", 4), value: 0 }, { ...moves.cell("remain", moves.rows), value: 10 }, { ...moves.cell("fix", moves.rows), value: "" },
      { ...expiring.cell("batch", 2), value: "G2" }, { ...expiring.cell("left", 2), value: 10 },
    ],
  },
  {
    name: "a new price starts on its day and leaves older bills alone",
    set: [
      ...changes.type(1, { date: "2027-03-01", item: "Consultation", cash: 600 }),
      ...visits.type(8, { date: "2027-03-01", patient: "7", service: "Consultation", qty: 1, payer: SELF, how: "Cash" }),
      ...visits.type(9, { date: "2027-03-01", patient: "8", service: "Consultation", qty: 1, payer: "SHA" }),
    ],
    expect: [
      { ...visits.cell("amount", 1), value: 500 }, { ...visits.cell("paid", 1), value: 500 }, { ...visits.cell("amount", 8), value: 600 }, { ...visits.cell("amount", 9), value: 700 },
      { ...services.cell("cashNow", 1), value: 600 }, { ...services.cell("coverNow", 1), value: 700 }, { ...services.cell("coverNow", 2), value: 200 },
    ],
  },
  {
    name: "a patient who pays later: the balance falls, and the money counts on the day it came",
    set: [
      ...paidLater.type(1, { date: "2027-02-15", patient: "3", amount: 150, paid: "Cash" }),
      ...paidLater.type(2, { date: "2027-02-16", patient: "3", amount: 60, paid: "Cash" }),
      ...paidLater.type(3, { date: "2027-02-16", patient: "99", amount: 60, paid: "Cash" }),
    ],
    expect: [
      { ...visits.cell("later", 4), value: 200 }, { ...visits.cell("owed", 4), value: 0 },
      { ...pl.cell("patients", 0), value: 600 }, { ...pl.cell("patients", 1), value: 270 },
      { ...paidLater.cell("fix", 1), value: "" }, { ...paidLater.cell("fix", 2), value: "More than this patient owed" }, { ...paidLater.cell("fix", 3), value: "Patient no. is not on Visits" },
    ],
  },
  {
    name: "money paid later clears the oldest visit first, whatever order the lines are in",
    set: [
      ...visits.type(10, { date: "2027-03-20", patient: "20", service: "Test", qty: 1, payer: SELF, how: NOT_PAID }),
      ...visits.type(11, { date: "2027-02-05", patient: "20", service: "Test", qty: 1, payer: SELF, how: NOT_PAID }),
      ...visits.type(12, { date: "2027-02-05", patient: "20", service: "Test", qty: 1, payer: SELF, how: NOT_PAID }),
      ...paidLater.type(4, { date: "2027-04-02", patient: "20", amount: 250, paid: "Cash" }),
    ],
    expect: [{ ...visits.cell("owed", 10), value: 200 }, { ...visits.cell("owed", 11), value: 0 }, { ...visits.cell("owed", 12), value: 150 }, { ...paidLater.cell("fix", 4), value: "" }],
  },
  {
    name: "a patient's later payment for an insured visit makes the claim smaller, and nothing else",
    set: [
      ...visits.type(13, { date: "2027-03-08", patient: "21", service: "Consultation", qty: 1, payer: "SHA", got: 100, how: "Cash", claim: "C3" }),
      ...visits.type(14, { date: "2027-03-01", patient: "21", service: "Test", qty: 1, payer: SELF, how: NOT_PAID }),
      ...claims.type(3, { no: "C3", payer: "SHA", sent: "2027-03-09" }),
      ...paidLater.type(5, { date: "2027-04-03", patient: "21", payer: "SHA", amount: 200, paid: "Cash" }),
      ...paidLater.type(6, { date: "2027-04-04", patient: "21", amount: 250, paid: "Cash" }),
    ],
    expect: [
      // The bill is 700: 100 that day, 200 later, so 400 to claim.
      { ...visits.cell("owed", 13), value: 400 }, { ...claims.cell("claimed", 3), value: 400 }, { ...claims.cell("waiting", 3), value: 400 },
      { ...visits.cell("owed", 14), value: 0 }, { ...pl.cell("patients", 3), value: 700 },
      { ...paidLater.cell("fix", 5), value: "" }, { ...paidLater.cell("fix", 6), value: "Insured visit? Pick who pays" },
    ],
  },
  {
    name: "a kind, insurer or clinician typed twice on Setup is counted once",
    set: [{ ...setup.listCell("kinds", KINDS - 1), value: "Consultation" }, { ...setup.listCell("payers", 3), value: "SHA" }, { ...setup.listCell("people", 1), value: "Dr A" }],
    expect: [
      { ...pl.cell("kind0", 0), value: 1_200 }, { ...pl.cell(`kind${KINDS - 1}`, 0), value: 0 }, { ...pl.cell("income", 0), value: 2_050 },
      { ...owedToYou.cell("payer", 4), value: "" }, { ...owedToYou.cell("billed", 4), value: 0 }, { ...clinicians.cell("name", 2), value: "" }, { ...clinicians.cell("amount", 2), value: 0 },
    ],
  },
];

const add = <T,>(rows: T[], f: (x: T) => number) => rows.reduce((t, x) => t + f(x), 0);
const mOf = (l: Line, k = "date") => (l[k] as Date | undefined)?.getUTCMonth();
const bills = demo.visits.map((v) => {
  const was = (key: string) => ((demo.changes.filter((c) => c.item === v.service && c[key] !== undefined && c.date! <= v.date!).at(-1) ?? demo.services.find((x) => x.name === v.service)!)[key]) as number | undefined;
  const bill = (v.qty as number) * ((v.price as number) ?? (v.payer === SELF ? was("cash")! : was("cover") ?? was("cash")!));
  const paid = (v.got as number) ?? (v.payer === SELF ? bill : 0);
  // The demo has no patient who pays later for two visits.
  const later = add(demo.paidLater.filter((p) => p.patient === v.patient && (p.payer ?? SELF) === v.payer), (p) => p.amount as number);
  return { month: mOf(v), payer: v.payer, claim: v.claim, by: v.by, bill, paid, owed: bill - paid - later };
});
const demoChecks: ExcelCheck[] = [{
  name: "demo income, claims and profit agree with a separate sum",
  set: [],
  expect: [
    ...[0, 1].flatMap((m) => {
      const income = add(bills.filter((b) => b.month === m), (b) => b.bill) - add(demo.answers.filter((a) => mOf(a) === m && a.what === REJECTED), (a) => a.amount as number);
      const costs = add(demo.moves.filter((x) => mOf(x) === m && x.what === "Bought"), (x) => x.cost as number) + add(demo.expenses.filter((e) => mOf(e) === m), (e) => e.amount as number);
      return [{ ...pl.cell("income", m), value: income }, { ...pl.cell("net", m), value: income - costs }, { ...pl.cell("patients", m), value: add(bills.filter((b) => b.month === m), (b) => b.paid) + add(demo.paidLater.filter((p) => mOf(p) === m), (p) => p.amount as number) }];
    }),
    ...demo.claims.map((c, i) => ({ ...claims.cell("claimed", i + 1), value: add(bills.filter((b) => b.claim === c.no), (b) => b.owed) })),
    ...[SELF, "SHA", INS, "Example Medical Cover"].map((p, i) => ({
      ...owedToYou.cell("unclaimed", i + 1), value: add(bills.filter((b) => b.payer === p && !b.claim), (b) => b.owed),
    })),
    { ...clinicians.cell("due", 1), value: add(bills.filter((b) => b.by === DR), (b) => b.bill) * 0.4 },
    { sheet: "Profit and loss", cell: "C3", value: "" },
  ],
}];

export const clinicPack: Template = {
  slug: "clinic-pack",
  preview: ["Owed to you", "Visits", "Claims", "Expiring", "Profit and loss"],
  checks,
  demoChecks,

  async build({ demo: filled, version }) {
    const wb = newWorkbook();
    const data = (rows: Line[]) => (filled ? rows : undefined);
    const lines = (t: Table) => t.rows.toLocaleString("en-KE");
    await startSheet(wb, {
      title: "Clinic pack",
      what: "Billing, SHA and insurance claims, supplies and profit for a small clinic.",
      steps: [
        "On the Setup sheet, type the first month of your year, your insurers, and your doctors and clinicians.",
        "On the Price list, add each service with its price, and the price for SHA and insurers if it is different.",
        "On the Visits sheet, add a line for each service a patient gets. If the patient pays it all, just pick how they paid. When a patient pays a balance on another day, add it on Paid later.",
        "When you send a claim, add it on the Claims sheet and write its number beside each visit in it. Each time they pay or reject some of it, add a line on Claim answers.",
        "When a price changes, add a line on Price changes with the day it starts. Don't type over the first one on the Price list, or past bills change too.",
        "Open Owed to you every week. It shows what you have not claimed yet and who is slow to pay.",
        "Add stock you buy, use or throw away on Stock moves. Expiring shows what to use first.",
      ],
      sheets: [
        ["Setup", "Insurers, clinicians and cost categories."],
        ["Price list", `Your services and prices. Room for ${services.rows}.`],
        ["Price changes", "New prices, and the day each one starts."],
        ["Visits", `One line for each service given. Room for ${lines(visits)} lines.`],
        ["Paid later", "What patients pay after the day of the visit."],
        ["Claims", `Claims to SHA and insurers. Room for ${claims.rows}.`],
        ["Claim answers", `Each payment or rejection, with its date. Room for ${lines(answers)} lines.`],
        ["Owed to you", "Unclaimed, waiting and rejected money for each payer."],
        [WHO, "What each clinician billed between two dates, and their share."],
        ["Supplies", "What is in stock and what to order."],
        ["Stock moves", `Supplies bought, used or lost. Room for ${lines(moves)} lines.`],
        ["Expiring", "Batches that have expired or soon will, earliest first."],
        ["Expenses", "Rent, wages and other costs. Not supplies."],
        ["Profit and loss", "Income, costs and profit for each month."],
      ],
      notes: [
        "Health records are protected by the Data Protection Act. Use patient numbers, never names or illnesses, and put a password on this file: File > Info > Protect Workbook > Encrypt with Password.",
        "This file is for billing and stock. It doesn't replace your patient records or SHA's own claims system.",
        "Income counts on the day of the visit, even if SHA pays later. A rejected claim takes income off in the month they reject it. If the patient then pays what was rejected, take it off that line on Claim answers and add it on Paid later, so it counts once.",
        "Medicines and supplies count as a cost when you buy them, so a big delivery makes that month's profit look lower.",
        "The pack is made for a clinic that is not registered for VAT. If you are, ask your accountant how to take VAT out of the profit.",
      ],
      version,
      paid: true,
    });
    await setup.draw(wb, filled);
    await protect(services.draw(wb, { title: "Price list", hint: "Leave the second price empty if SHA and insurers pay the same.", data: data(demo.services), freezeCol: 2 }));
    await protect(changes.draw(wb, { title: "Price changes", hint: "One line each time a price changes. Leave a price that stays the same empty.", data: data(demo.changes) }));
    await protect(visits.draw(wb, { title: "Visits and billing", hint: "One line for each service. Use the patient's number, never the name.", data: data(demo.visits) }));
    await protect(paidLater.draw(wb, { title: "Paid later", hint: "One line each time a patient pays for an earlier visit. It clears their oldest visit with that payer first.", data: data(demo.paidLater) }));
    await protect(claims.draw(wb, { title: "Claims", hint: "One line for each claim. The amount comes from the visits that carry its number.", data: data(demo.claims) }));
    await protect(answers.draw(wb, { title: "Claim answers", hint: "One line each time SHA or an insurer pays or rejects part of a claim. A claim can have several.", data: data(demo.answers) }));

    const ow = owedToYou.draw(wb, { title: "Owed to you", hint: `For "${SELF}", Not claimed yet is what patients still owe.` });
    say(ow, "B3", `"Not claimed yet: KES "&TEXT(SUM(${owedToYou.all("unclaimed")})-${owedToYou.at("unclaimed", 5)},"#,##0")&".  Claims waiting: KES "&TEXT(SUM(${claims.all("waiting")}),"#,##0")&".  Patients owe: KES "&TEXT(${owedToYou.at("unclaimed", 5)},"#,##0")&"."`, { bold: true, color: COLOR.brand });
    await protect(ow);

    const cl = clinicians.draw(wb, { title: WHO, hint: "Type two dates to see what each person billed between them.", data: filled ? [{ share: 0.4 }, {}, {}] : undefined });
    ([["C4", "From", setup.ref("start")], ["C5", "To", today]] as const).forEach(([ref, label, f]) => {
      text(cl, `B${ref.slice(1)}`, label, { bold: true });
      const c = input(cl, ref, null, FORMAT.date);
      c.value = { formula: f } as never;
      c.alignment = { horizontal: "left" };
      onlyDates(cl, ref);
    });
    await protect(cl);

    await protect(supplies.draw(wb, { title: "Supplies", hint: "List each medicine or supply once. The white columns fill in from Stock moves.", data: data(demo.supplies), freezeCol: 2 }));
    await protect(moves.draw(wb, { title: "Stock moves", hint: `One line each time stock comes in or goes out. For stock you had before you began, pick "${BROUGHT[1]}".`, data: data(demo.moves) }));
    await drawExpiring(wb, expiring, moves, today, setup.ref("alert"));
    await protect(expenses.draw(wb, { title: "Expenses", hint: `${EXPENSES_HINT} Medicines and supplies go on Stock moves.`, data: data(demo.expenses) }));
    await protect(await pl.draw(wb, { title: "Profit and loss", hint: "Worked out from the other sheets. Nothing to type here.", start: setup.ref("start"), tables: [services, changes, visits, paidLater, claims, answers, supplies, moves, expenses] }));
    await licenceSheet(wb, true);
    return wb;
  },
};
