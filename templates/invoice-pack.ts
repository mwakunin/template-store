// Invoice, quotation and receipt: one page each, sharing the business details.
import { VAT_RATE } from "./rates";
import {
  addSheet, banner, BOX, calc, choose, COLOR, day, FORMAT, headers, input, licenceSheet, newWorkbook, onlyAmounts,
  onlyDates, protect, startSheet, text, type Sheet, type Template,
} from "./kit";

const LINES = 12;
const FIRST = 15;
const LAST = FIRST + LINES - 1;
const TOTALS = LAST + 1; // the "Before VAT" row
const B = "'My business'!";

interface Line { what: string; qty: number; price: number; vat: "VAT" | "No VAT" }
const demoLines: Line[] = [
  { what: "Office chair, high back", qty: 4, price: 8_500, vat: "VAT" },
  { what: "Desk, 1.4 m, mahogany finish", qty: 2, price: 14_200, vat: "VAT" },
  { what: "Delivery within Thika", qty: 1, price: 1_500, vat: "No VAT" },
];

function businessHeader(ws: Sheet, title: string): void {
  ws.mergeCells("B1:D1");
  calc(ws, "B1", `IF(${B}C4="","Your business name",${B}C4)`, "@", { bold: true, color: COLOR.brand }).font = {
    name: "Calibri", size: 20, bold: true, color: { argb: COLOR.brand },
  };
  ws.getCell("B1").border = {};
  ws.getRow(1).height = 32;
  ws.mergeCells("E1:F1");
  text(ws, "E1", title, { bold: true, size: 20, align: "right" });
  const small = (ref: string, formula: string) => {
    calc(ws, ref, formula, "@", { color: COLOR.muted }).border = {};
  };
  small("B2", `${B}C6&""`);
  small("B3", `IF(${B}C7="","","Tel: "&${B}C7)&IF(${B}C8="","","   Email: "&${B}C8)`);
  small("B4", `IF(${B}C5="","","KRA PIN: "&${B}C5)`);
  for (let c = 2; c <= 6; c++) ws.getCell(5, c).border = { bottom: { style: "medium", color: { argb: COLOR.brand } } };
}

function lineTable(ws: Sheet, demo: boolean): void {
  headers(ws, FIRST - 1, 2, ["Description", "Quantity", "Price each (KES)", "VAT?", "Amount (KES)"]);
  for (let i = 0; i < LINES; i++) {
    const r = FIRST + i;
    const l = demo ? demoLines[i] : undefined;
    input(ws, `B${r}`, l?.what ?? null);
    input(ws, `C${r}`, l?.qty ?? null, "General");
    input(ws, `D${r}`, l?.price ?? null, FORMAT.money);
    input(ws, `E${r}`, l?.vat ?? null).alignment = { horizontal: "center" };
    calc(ws, `F${r}`, `C${r}*D${r}`, FORMAT.moneyOrBlank);
  }
  onlyAmounts(ws, `C${FIRST}:D${LAST}`);
  choose(ws, `E${FIRST}:E${LAST}`, '"VAT,No VAT"');
  const total = (r: number, label: string, formula: string, strong = false) => {
    text(ws, `E${r}`, label, { bold: strong, align: "right" });
    calc(ws, `F${r}`, formula, FORMAT.money, { bold: strong, soft: strong });
  };
  total(TOTALS, "Before VAT", `SUM(F${FIRST}:F${LAST})`);
  total(TOTALS + 1, "VAT", `IF(${B}C9="Yes",ROUND(SUMIF(E${FIRST}:E${LAST},"VAT",F${FIRST}:F${LAST})*${B}C10,2),0)`);
  total(TOTALS + 2, "Total KES", `F${TOTALS}+F${TOTALS + 1}`, true);
}

function party(ws: Sheet, who: string, demo: boolean, fields: [string, string | number | Date | null, string?][]): void {
  text(ws, "B7", who, { bold: true, color: COLOR.brand });
  input(ws, "B8", demo ? "Kamau & Sons Hardware" : null);
  input(ws, "B9", demo ? "P051234567X" : null);
  input(ws, "B10", demo ? "Thika Road, Nairobi" : null);
  text(ws, "B11", "Name, KRA PIN and address", { size: 9, color: COLOR.muted });
  fields.forEach(([label, value, format], i) => {
    const r = 7 + i;
    text(ws, `E${r}`, label, { align: "right" });
    input(ws, `F${r}`, value, format).alignment = { horizontal: "right" };
  });
}

function payBox(ws: Sheet, r: number): void {
  text(ws, `B${r}`, "How to pay", { bold: true, color: COLOR.brand });
  const line = (n: number, formula: string) => { calc(ws, `B${r + n}`, formula, "@").border = {}; };
  line(1, `IF(${B}C13="","","M-Pesa Till: "&${B}C13&"   ")&IF(${B}C14="","","M-Pesa Paybill: "&${B}C14&IF(${B}C15="","","   Account: "&${B}C15))`);
  line(2, `IF(${B}C16="","","Bank: "&${B}C16)`);
}

/** A switch beside the page that turns the yellow cells white, so documents print clean. */
function readyToSend(ws: Sheet, inputs: string): void {
  text(ws, "H2", "Ready to send?", { bold: true });
  input(ws, "H3", "No");
  choose(ws, "H3", '"Yes,No"');
  text(ws, "H4", "Yes hides the yellow", { size: 9, color: COLOR.muted });
  ws.addConditionalFormatting({
    ref: inputs,
    rules: [{ type: "expression", priority: 1, formulae: ['$H$3="Yes"'], style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: COLOR.white } } } }],
  });
}

export const invoicePack: Template = {
  slug: "invoice-pack",
  preview: ["Invoice", "Quotation", "Receipt"],
  checks: [
    {
      name: "VAT only on the lines marked VAT, and only when registered",
      set: [
        { sheet: "My business", cell: "C9", value: "Yes" },
        { sheet: "Invoice", cell: "C15", value: 2 }, { sheet: "Invoice", cell: "D15", value: 1_000 }, { sheet: "Invoice", cell: "E15", value: "VAT" },
        { sheet: "Invoice", cell: "C26", value: 3 }, { sheet: "Invoice", cell: "D26", value: 500 }, { sheet: "Invoice", cell: "E26", value: "No VAT" },
      ],
      expect: [
        { sheet: "Invoice", cell: `F${TOTALS}`, value: 3_500 },
        { sheet: "Invoice", cell: `F${TOTALS + 1}`, value: 320 },
        { sheet: "Invoice", cell: `F${TOTALS + 2}`, value: 3_820 },
      ],
    },
    {
      name: "no VAT when not registered",
      set: [{ sheet: "My business", cell: "C9", value: "No" }],
      expect: [
        { sheet: "Invoice", cell: `F${TOTALS + 1}`, value: 0 },
        { sheet: "Invoice", cell: `F${TOTALS + 2}`, value: 3_500 },
      ],
    },
    {
      name: "receipt balance",
      set: [
        { sheet: "Receipt", cell: "C12", value: 3_820 },
        { sheet: "Receipt", cell: "C13", value: 2_000 },
      ],
      expect: [{ sheet: "Receipt", cell: "C14", value: 1_820 }],
    },
  ],
  demoChecks: [
    {
      name: "demo invoice total",
      set: [],
      // 4 x 8,500 + 2 x 14,200 = 62,400 with VAT 9,984; plus 1,500 without.
      expect: [
        { sheet: "Invoice", cell: `F${TOTALS}`, value: 63_900 },
        { sheet: "Invoice", cell: `F${TOTALS + 2}`, value: 73_884 },
        { sheet: "Quotation", cell: `F${TOTALS + 2}`, value: 73_884 },
      ],
    },
  ],

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "Invoice, quotation and receipt pack",
      what: "Fill in your business once, then print or send clean one-page documents.",
      steps: [
        "Fill in the My business sheet. Your details then show on every document.",
        "Open Invoice, Quotation or Receipt and type in the yellow cells.",
        "Choose Yes under Ready to send? beside the page. The yellow goes away.",
        "Print it, or save it as a PDF: File > Save As, then choose PDF.",
        "Keep a clean copy of this file and save each document under its own number.",
      ],
      sheets: [
        ["My business", "Your name, KRA PIN, contacts, VAT and how customers pay you."],
        ["Quotation", "A price offer, before the work."],
        ["Invoice", "What the customer owes you."],
        ["Receipt", "Proof that they paid, with any balance left."],
      ],
      notes: [
        "KRA requires every business to issue its invoices through eTIMS. This invoice does not send anything to KRA, so issue the eTIMS invoice as well and write its number in the box on the sheet.",
        "If you are not registered for VAT, choose No on the My business sheet and no VAT is added.",
      ],
      version,
      paid: false,
    });

    const me = addSheet(wb, "My business", { widths: [3, 30, 46, 50, 3] });
    banner(me, "My business", "Fill this in once.", 5);
    const field = (r: number, label: string, value: string | number | null, help = "", format?: string) => {
      text(me, `B${r}`, label, { bold: true });
      input(me, `C${r}`, value, format).alignment = { horizontal: "left" };
      text(me, `D${r}`, help, { color: COLOR.muted });
    };
    field(4, "Business name", demo ? "Baraka Office Supplies" : null);
    field(5, "KRA PIN", demo ? "P059876543A" : null);
    field(6, "Address", demo ? "Kenyatta Highway, Thika" : null);
    field(7, "Phone", demo ? "0700 000 000" : null, "", "@");
    field(8, "Email", demo ? "sales@example.co.ke" : null);
    field(9, "Registered for VAT?", demo ? "Yes" : "No", "Yes adds VAT to the lines you mark");
    field(10, "VAT rate", VAT_RATE, "16% is the standard rate", "0%");
    choose(me, "C9", '"Yes,No"');
    text(me, "B12", "How customers pay you", { bold: true, size: 13, color: COLOR.brand });
    field(13, "M-Pesa Till number", demo ? "000000" : null, "Leave blank if you don't have one", "@");
    field(14, "M-Pesa Paybill number", null, "", "@");
    field(15, "Paybill account number", null, "", "@");
    field(16, "Bank details", demo ? "Example Bank, Thika, 0100000000000" : null, "Bank, branch and account number");
    await protect(me);

    const widths = [3, 44, 12, 18, 16, 20, 3, 22];

    const quote = addSheet(wb, "Quotation", { widths });
    businessHeader(quote, "QUOTATION");
    party(quote, "Quotation for", demo, [
      ["Quotation no.", demo ? "QT-014" : null, "@"],
      ["Date", demo ? day(2027, 1, 12) : null, FORMAT.date],
      ["Good until", demo ? day(2027, 1, 26) : null, FORMAT.date],
    ]);
    onlyDates(quote, "F8:F9");
    lineTable(quote, demo);
    text(quote, `B${TOTALS + 1}`, "Notes", { bold: true, color: COLOR.brand });
    quote.mergeCells(`B${TOTALS + 2}:D${TOTALS + 4}`);
    input(quote, `B${TOTALS + 2}`, demo ? "50% deposit with the order. Delivery in 5 working days." : null).alignment = { wrapText: true, vertical: "top" };
    readyToSend(quote, `B8:B10 F7:F9 B${FIRST}:E${LAST} B${TOTALS + 2}:D${TOTALS + 4}`);
    quote.pageSetup.printArea = `B1:F${TOTALS + 5}`;
    await protect(quote);

    const inv = addSheet(wb, "Invoice", { widths });
    businessHeader(inv, "INVOICE");
    party(inv, "Invoice to", demo, [
      ["Invoice no.", demo ? "INV-027" : null, "@"],
      ["Date", demo ? day(2027, 1, 18) : null, FORMAT.date],
      ["Pay by", demo ? day(2027, 2, 1) : null, FORMAT.date],
      ["eTIMS invoice no.", null, "@"],
    ]);
    onlyDates(inv, "F8:F9");
    lineTable(inv, demo);
    payBox(inv, TOTALS + 1);
    readyToSend(inv, `B8:B10 F7:F10 B${FIRST}:E${LAST}`);
    inv.pageSetup.printArea = `B1:F${TOTALS + 5}`;
    await protect(inv);

    const rec = addSheet(wb, "Receipt", { widths: [3, 30, 26, 14, 18, 20, 3, 22] });
    businessHeader(rec, "RECEIPT");
    const r = (n: number, label: string, value: string | number | Date | null, format?: string) => {
      text(rec, `B${n}`, label, { bold: true });
      input(rec, `C${n}`, value, format).alignment = { horizontal: "left" };
    };
    r(7, "Receipt no.", demo ? "RC-031" : null, "@");
    r(8, "Date", demo ? day(2027, 1, 20) : null, FORMAT.date);
    r(9, "Received from", demo ? "Kamau & Sons Hardware" : null);
    r(10, "For", demo ? "Office furniture" : null);
    r(11, "Invoice no.", demo ? "INV-027" : null, "@");
    r(12, "Amount owed (KES)", demo ? 73_884 : null, FORMAT.money);
    r(13, "Amount paid now (KES)", demo ? 50_000 : null, FORMAT.money);
    text(rec, "B14", "Balance left (KES)", { bold: true });
    calc(rec, "C14", "C12-C13", FORMAT.money, { bold: true, soft: true, align: "left" });
    r(15, "Paid by", demo ? "M-Pesa" : null);
    r(16, "M-Pesa code or cheque no.", demo ? "TAK0EXAMPL" : null, "@");
    choose(rec, "C15", '"Cash,M-Pesa,Bank,Cheque,Card"');
    onlyDates(rec, "C8");
    onlyAmounts(rec, "C12:C13");
    text(rec, "B19", "Received by", { bold: true });
    rec.getCell("C19").border = { bottom: BOX.bottom };
    text(rec, "B21", "Thank you for your business.", { color: COLOR.muted });
    readyToSend(rec, "C7:C13 C15:C16");
    rec.pageSetup.printArea = "B1:F22";
    await protect(rec);

    await licenceSheet(wb, false);
    // Quotation comes before Invoice in the file because that is the order of use.
    return wb;
  },
};
