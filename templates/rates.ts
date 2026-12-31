// The only place statutory rates live. When one changes, edit it here, bump the
// version of the templates that use it (src/lib/catalog.ts), and run
// `pnpm templates`: every sheet is rebuilt and checked again.

/** Kenyan monthly payroll rules for pay dates up to `validTo`. Amounts in KES. */
export const PAYE_RATES = {
  checkedOn: "30 December 2026",
  /** NSSF limits normally change each February; the 2027 ones are not published. */
  validTo: new Date(Date.UTC(2027, 0, 31)),
  bands: [
    { from: 0, upTo: 24_000, rate: 0.1 },
    { from: 24_000, upTo: 32_333, rate: 0.25 },
    { from: 32_333, upTo: 500_000, rate: 0.3 },
    { from: 500_000, upTo: 800_000, rate: 0.325 },
    { from: 800_000, upTo: null, rate: 0.35 },
  ],
  personalRelief: 2_400,
  insuranceReliefRate: 0.15,
  insuranceReliefCap: 5_000,
  nssfRate: 0.06,
  nssfLowerLimit: 9_000,
  nssfUpperLimit: 108_000,
  /**
   * How much of overtime and bonuses NSSF is charged on: 1 is all of it. The NSSF
   * Act (No. 45 of 2013, section 2) leaves "fluctuating emoluments" out of the pay
   * it is charged on. Legal Notice 80 of 2014 says these are extra earnings not paid
   * on a fixed basis, "including" leave allowance, "but including bonuses,
   * commissions, overtime, shift pay, house allowance and service charge". So leave
   * allowance is out. For overtime and bonuses the words can be read both ways, and
   * payroll guides disagree. All of it is the higher of the two readings.
   */
  nssfShareOfExtras: 1,
  shifRate: 0.0275,
  /** Widely reported, not yet seen in an official SHA document. */
  shifMinimum: 300,
  housingLevyRate: 0.015,
  pensionCap: 30_000,
  /** KRA P9 form, columns E1 to E3: lowest of 30% of basic pay, actual, 30,000. */
  pensionShareOfBasic: 0.3,
  mortgageInterestCap: 30_000,
  medicalFundCap: 15_000,
  /** KES a month for each employee, paid by the employer. KRA's guide to the simplified PAYE return. */
  nitaLevy: 50,
} as const;

export const VAT_RATE = 0.16;

/** Monthly rental income tax, from KRA's 2026/27 brochure. Homes only, resident landlords only. */
export const RENTAL_RATES = {
  tax: 0.075,
  /** Housing levy on rent received. */
  housingLevy: 0.015,
  /** The tax applies when a year's rent is above the first and not above the second. */
  yearFrom: 288_000,
  yearTo: 15_000_000,
  /** Return and payment are due by this day of the next month. */
  dueDay: 20,
} as const;

export interface PayInputs {
  basic: number;
  /** Paid regularly. */
  allowances: number;
  overtime?: number;
  /**
   * Bonuses and other pay that isn't regular. It is taxed, but KRA leaves it out
   * of the pay the Housing Levy is charged on: public notice of 15 August 2023,
   * kra.go.ke/news-center/public-notices/1979-affordable-housing-levy-ahl.
   */
  oneOff?: number;
  /** Leave allowance. As a bonus, and with no NSSF: see nssfShareOfExtras. */
  leave?: number;
  pension: number;
  insurance: number;
  mortgageInterest: number;
  medicalFund: number;
}

export interface PayResult {
  gross: number;
  nssf: number;
  shif: number;
  housingLevy: number;
  taxable: number;
  paye: number;
  net: number;
  employerCost: number;
}

/**
 * The same calculation as the PAYE sheet, written separately from its formulas.
 * The build compares the two, so a slip in either one shows up.
 */
export function calculatePay(i: PayInputs): PayResult {
  const r = PAYE_RATES;
  const { overtime = 0, oneOff = 0, leave = 0 } = i;
  const gross = i.basic + i.allowances + overtime + oneOff + leave;
  const nssf = Math.min(i.basic + i.allowances + (overtime + oneOff) * r.nssfShareOfExtras, r.nssfUpperLimit) * r.nssfRate;
  const shif = gross > 0 ? Math.max(gross * r.shifRate, r.shifMinimum) : 0;
  const housingLevy = (i.basic + i.allowances + overtime) * r.housingLevyRate;
  const pension = Math.min(nssf + i.pension, r.pensionCap, i.basic * r.pensionShareOfBasic);
  const taxable = Math.max(
    0,
    gross - pension - shif - housingLevy
      - Math.min(i.mortgageInterest, r.mortgageInterestCap)
      - Math.min(i.medicalFund, r.medicalFundCap),
  );

  let tax = 0;
  for (const band of r.bands) {
    if (taxable > band.from) {
      tax += (Math.min(taxable, band.upTo ?? Infinity) - band.from) * band.rate;
    }
  }
  const relief = r.personalRelief + Math.min(i.insurance * r.insuranceReliefRate, r.insuranceReliefCap);
  const paye = Math.max(0, tax - relief);

  return {
    gross,
    nssf,
    shif,
    housingLevy,
    taxable,
    paye,
    net: gross - nssf - shif - housingLevy - paye - i.pension - i.medicalFund,
    employerCost: gross + nssf + housingLevy,
  };
}
