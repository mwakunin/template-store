// PAYE and net pay for one employee, one month.
import { PAYE_RATES as R, calculatePay, type PayInputs } from "./rates";
import {
  addSheet, banner, BOX, calc, COLOR, FORMAT, headers, input, licenceSheet, newWorkbook, onlyAmounts, protect,
  startSheet, text, type ExcelCheck, type Template,
} from "./kit";

const S = "Calculator";
const IN = { basic: "C5", allowances: "C6", pension: "C7", medicalFund: "C8", insurance: "C9", mortgageInterest: "C10" };
const OUT = {
  gross: "C14", nssf: "C15", shif: "C16", housingLevy: "C17", paye: "C18", net: "C21", employerCost: "C27", taxable: "C37",
};

function check(name: string, i: PayInputs): ExcelCheck {
  const e = calculatePay(i);
  return {
    name,
    set: (Object.keys(IN) as (keyof typeof IN)[]).map((k) => ({ sheet: S, cell: IN[k], value: i[k] })),
    expect: (Object.keys(OUT) as (keyof typeof OUT)[]).map((k) => ({ sheet: S, cell: OUT[k], value: e[k] })),
  };
}
const pay = (basic: number, rest: Partial<PayInputs> = {}): PayInputs => ({
  basic, allowances: 0, pension: 0, insurance: 0, mortgageInterest: 0, medicalFund: 0, ...rest,
});

export const payeCalculator: Template = {
  slug: "paye-calculator",
  preview: [S, "Rates"],
  checks: [
    // The worked example in the payroll plan, typed in by hand rather than calculated.
    // It must stay first and fill in only basic pay: most people leave the other
    // boxes blank, and Excel's MIN skips a blank cell instead of reading it as zero.
    {
      name: "50,000 with every other box blank matches the hand-worked example",
      set: [{ sheet: S, cell: IN.basic, value: 50_000 }],
      expect: [
        { sheet: S, cell: OUT.nssf, value: 3_000 },
        { sheet: S, cell: OUT.shif, value: 1_375 },
        { sheet: S, cell: OUT.housingLevy, value: 750 },
        { sheet: S, cell: OUT.taxable, value: 44_875 },
        { sheet: S, cell: OUT.paye, value: 5_845.85 },
        { sheet: S, cell: OUT.net, value: 39_029.15 },
        { sheet: S, cell: OUT.employerCost, value: 53_750 },
      ],
    },
    check("no pay", pay(0)),
    check("low pay uses the SHIF minimum", pay(8_000)),
    check("NSSF lower limit", pay(9_000)),
    check("first band edge", pay(24_000)),
    check("second band", pay(32_333)),
    check("NSSF upper limit", pay(108_000)),
    check("just above the NSSF upper limit", pay(108_001)),
    check("third band edge", pay(500_000)),
    check("fourth band edge", pay(800_000)),
    check("top band", pay(1_000_000)),
    check("allowances", pay(60_000, { allowances: 25_000 })),
    check("reliefs above their limits", pay(400_000, { pension: 50_000, insurance: 60_000, mortgageInterest: 45_000, medicalFund: 20_000 })),
    check("reliefs below their limits", pay(150_000, { pension: 5_000, insurance: 4_000, mortgageInterest: 12_000, medicalFund: 3_000 })),
    check("pension limited to 30% of basic pay", pay(20_000, { allowances: 60_000, pension: 10_000 })),
  ],
  demoChecks: [],

  async build({ demo, version }) {
    const wb = newWorkbook();
    await startSheet(wb, {
      title: "PAYE and net pay calculator",
      what: "Works out one employee's pay for one month, with every step shown.",
      steps: [
        "Open the Calculator sheet.",
        "Type the pay and any deductions in the yellow cells.",
        "Read the net pay and what the employer owes. The steps below them show how the PAYE was reached.",
      ],
      sheets: [
        [S, "Pay in, net pay out."],
        ["Rates", "The rates and limits the calculator uses, and when they were checked."],
      ],
      notes: [
        `Rates checked on ${R.checkedOn}. NSSF limits normally change every February, so the calculator warns you after 31 January 2027.`,
        "It is for employees who live in Kenya and are paid monthly. It does not cover casual workers or employees who are not resident.",
        "Amounts are shown to the cent. Your PAYE return may round them.",
      ],
      version,
      paid: false,
    });

    // --- Rates -------------------------------------------------------------
    // Built before the calculator's formulas are written so the refs are fixed.
    const calcWs = addSheet(wb, S, { widths: [3, 34, 15, 44, 3] });
    const rates = addSheet(wb, "Rates", { widths: [3, 44, 16, 16, 12, 40, 3], tab: COLOR.muted });
    banner(rates, "Rates used", `Checked on ${R.checkedOn}. For pay dates up to the end date below.`, 7);
    text(rates, "B4", "Use for pay dates up to", { bold: true });
    text(rates, "C4", R.validTo, { bold: true, format: FORMAT.date, align: "left" });
    text(rates, "B6", "PAYE bands (a month)", { bold: true, size: 13, color: COLOR.brand });
    headers(rates, 7, 2, ["Band", "From (KES)", "To (KES)", "Rate"]);
    const bandNames = ["First band", "Second band", "Third band", "Fourth band", "Top band"];
    R.bands.forEach((b, i) => {
      const r = 8 + i;
      text(rates, `B${r}`, bandNames[i]).border = BOX;
      text(rates, `C${r}`, b.from, { format: "#,##0" }).border = BOX;
      text(rates, `D${r}`, b.upTo ?? 999_999_999, { format: b.upTo ? "#,##0" : '"and above"', align: "right" }).border = BOX;
      text(rates, `E${r}`, b.rate, { format: FORMAT.percent }).border = BOX;
    });
    text(rates, "B14", "Other rates and limits", { bold: true, size: 13, color: COLOR.brand });
    headers(rates, 15, 2, ["Item", "Value"]);
    const items: [string, number, string, string][] = [
      ["Personal relief", R.personalRelief, "#,##0", "KRA PAYE brochure 2026"],
      ["Insurance relief, share of premiums", R.insuranceReliefRate, FORMAT.rate, "KRA PAYE brochure 2026"],
      ["Insurance relief, most in a month", R.insuranceReliefCap, "#,##0", "KRA PAYE brochure 2026"],
      ["NSSF, employee and employer each", R.nssfRate, FORMAT.rate, "NSSF notice, February 2026"],
      ["NSSF lower limit (Tier I)", R.nssfLowerLimit, "#,##0", "NSSF notice, February 2026"],
      ["NSSF upper limit (Tier II)", R.nssfUpperLimit, "#,##0", "NSSF notice, February 2026"],
      ["SHIF, employee only", R.shifRate, FORMAT.rate, "Social Health Authority"],
      ["SHIF, least in a month", R.shifMinimum, "#,##0", "Widely reported; confirm with SHA"],
      ["Housing Levy, employee and employer each", R.housingLevyRate, FORMAT.rate, "Affordable Housing Act 2024"],
      ["Pension before tax, most in a month", R.pensionCap, "#,##0", "KRA P9 form, column E3"],
      ["Pension before tax, share of basic pay", R.pensionShareOfBasic, FORMAT.rate, "KRA P9 form, column E1"],
      ["Mortgage interest before tax, most in a month", R.mortgageInterestCap, "#,##0", "KRA PAYE brochure 2026"],
      ["Medical fund before tax, most in a month", R.medicalFundCap, "#,##0", "KRA PAYE brochure 2026"],
    ];
    const at: Record<string, string> = {};
    items.forEach(([label, value, format, source], i) => {
      const r = 16 + i;
      text(rates, `B${r}`, label).border = BOX;
      text(rates, `C${r}`, value, { format }).border = BOX;
      text(rates, `D${r}`, source, { color: COLOR.muted });
      at[label] = `Rates!$C$${r}`;
    });
    const [relief, insRate, insCap, nssfRate, nssfLow, nssfHigh, shifRate, shifMin, levy, penCap, penShare, mortCap, medCap] =
      items.map(([label]) => at[label]);
    await protect(rates);

    // --- Calculator ----------------------------------------------------------
    const ws = calcWs;
    banner(ws, "PAYE and net pay calculator", "Type in the yellow cells. Everything else is worked out.", 5);
    calc(ws, "B3", `IF(TODAY()>Rates!$C$4,"These rates may be out of date. Get the newest version before you use them.","")`, "@", { bold: true, color: COLOR.alert }).border = {};

    text(ws, "B4", "Pay for the month", { bold: true, size: 13, color: COLOR.brand });
    const example: PayInputs = demo
      ? { basic: 85_000, allowances: 15_000, pension: 4_000, medicalFund: 0, insurance: 3_500, mortgageInterest: 0 }
      : pay(0);
    const row = (ref: string, label: string, help: string, value: number) => {
      const r = ref.slice(1);
      text(ws, `B${r}`, label);
      text(ws, `D${r}`, help, { color: COLOR.muted });
      input(ws, ref, value || null, FORMAT.money);
    };
    row(IN.basic, "Basic pay", "Before any deductions", example.basic);
    row(IN.allowances, "Cash allowances and overtime", "House, transport. No bonus or leave allowance", example.allowances);
    row(IN.pension, "Other pension taken from pay", "On top of NSSF, registered scheme", example.pension);
    row(IN.medicalFund, "Post-retirement medical fund", "Taken from pay", example.medicalFund);
    row(IN.insurance, "Insurance the employee pays", "Premiums for life, health or education", example.insurance);
    row(IN.mortgageInterest, "Mortgage interest", "Paid by the employee on the home they live in", example.mortgageInterest);
    onlyAmounts(ws, "C5:C10");

    const out = (r: number, label: string, help: string, formula: string, strong = false) => {
      text(ws, `B${r}`, label, { bold: strong });
      text(ws, `D${r}`, help, { color: COLOR.muted });
      calc(ws, `C${r}`, formula, FORMAT.money, { bold: strong, soft: strong });
    };
    text(ws, "B13", "Payslip", { bold: true, size: 13, color: COLOR.brand });
    out(14, "Gross pay", "", "C5+C6");
    out(15, "NSSF", "Tier I and Tier II", `MIN(C14,${nssfHigh})*${nssfRate}`);
    out(16, "SHIF", "", `IF(C14>0,MAX(C14*${shifRate},${shifMin}),0)`);
    out(17, "Housing Levy", "", `C14*${levy}`);
    out(18, "PAYE", "From the steps below", "MAX(0,C43-C46)");
    out(19, "Other pension", "", "C7+0");
    out(20, "Medical fund", "", "C8+0");
    out(21, "Net pay", "What the employee receives", "C14-SUM(C15:C20)", true);

    text(ws, "B23", "What it costs the employer", { bold: true, size: 13, color: COLOR.brand });
    out(24, "Gross pay", "", "C14");
    out(25, "Employer's NSSF", "Same as the employee's", "C15");
    out(26, "Employer's Housing Levy", "Same as the employee's", "C17");
    out(27, "Total cost", "", "SUM(C24:C26)", true);

    text(ws, "B29", "How the PAYE is worked out", { bold: true, size: 13, color: COLOR.brand });
    out(30, "Gross pay", "", "C14");
    out(31, "Less NSSF and other pension", "Up to the limits on the Rates sheet", `MIN(C15+C7,${penCap},C5*${penShare})`);
    out(32, "Less SHIF", "", "C16");
    out(33, "Less Housing Levy", "", "C17");
    out(34, "Less mortgage interest", "Up to the limit", `MIN(C10+0,${mortCap})`);
    out(35, "Less medical fund", "Up to the limit", `MIN(C8+0,${medCap})`);
    text(ws, "D36", "");
    out(37, "Taxable pay", "", "MAX(0,C30-SUM(C31:C35))", true);
    R.bands.forEach((_, i) => {
      const r = 38 + i;
      const b = 8 + i;
      text(ws, `B${r}`, `Tax in the ${bandNames[i].toLowerCase()}`);
      calc(ws, `D${r}`, `TEXT(Rates!$E$${b},"0.0%")&" on pay above KES "&TEXT(Rates!$C$${b},"#,##0")`, "@", { color: COLOR.muted }).border = {};
      calc(ws, `C${r}`, `MAX(0,MIN($C$37,Rates!$D$${b})-Rates!$C$${b})*Rates!$E$${b}`);
    });
    out(43, "Tax before relief", "", "SUM(C38:C42)", true);
    out(44, "Personal relief", "", `${relief}`);
    out(45, "Insurance relief", "Share of premiums, up to the limit", `MIN(C9*${insRate},${insCap})`);
    out(46, "Total relief", "", "C44+C45", true);
    text(ws, "B48", "NSSF split", { bold: true, size: 13, color: COLOR.brand });
    out(49, "Tier I", "Pay up to the lower limit", `MIN(C14,${nssfLow})*${nssfRate}`);
    out(50, "Tier II", "Pay between the two limits", "C15-C49");
    await protect(ws);

    await licenceSheet(wb, false);
    return wb;
  },
};
