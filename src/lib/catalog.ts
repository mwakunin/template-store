// Everything the store sells. The only place prices and versions live.
//
// `slug` ties a product to its generator in templates/ and to its file in
// private/templates/. catalog.test.ts fails if the generator is
// missing. Without the file, the store takes no orders for it.

export const CATEGORIES = [
  { id: "books", name: "Books and reports" },
  { id: "tax", name: "Tax and payroll" },
  { id: "packs", name: "Industry packs" },
  { id: "forms", name: "Business forms" },
] as const;
export type CategoryId = (typeof CATEGORIES)[number]["id"];

export interface Product {
  slug: string;
  name: string;
  /** One line, for cards and search results. */
  summary: string;
  description: string;
  category: CategoryId;
  /** Integer cents, zero for a free template. Always whole shillings: M-Pesa takes no cents. */
  priceCents: number;
  version: string;
  updatedOn: string;
  /** Versions before this one, oldest first. Buyers whose year has ended still get theirs, so keep the files too. */
  earlier?: { version: string; updatedOn: string }[];
  sheets: { name: string; what: string }[];
  /** What a buyer should know before paying. */
  limits?: string[];
}

export const PRODUCTS: Product[] = [
  {
    slug: "monthly-books",
    name: "Bookkeeping and monthly profit and loss",
    summary: "Type your sales and expenses. See your profit every month.",
    description:
      "For a business that has outgrown a notebook. Record each sale and cost once, and the file works out your profit for every month, who owes you, what you owe suppliers, and which costs have no eTIMS invoice.",
    category: "books",
    priceCents: 99_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Sales", what: "Every sale, how it was paid, and the VAT in it" },
      { name: "Expenses", what: "Every cost, with its eTIMS invoice number" },
      { name: "Profit and loss", what: "Sales, costs and profit for 12 months and the year" },
      { name: "Owed and tax", what: "Unpaid sales and bills, missing eTIMS invoices, a VAT estimate" },
      { name: "Setup", what: "Your categories and VAT status" },
    ],
  },
  {
    slug: "mpesa-statement",
    name: "M-Pesa statement analyser",
    summary: "Paste your statement. See where the money went.",
    description:
      "Paste a phone, till or paybill statement and each line is sorted for you: customers, suppliers, bills, airtime, charges. Add your own rules for the names you know, and read the totals month by month.",
    category: "books",
    priceCents: 99_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Statement", what: "Where you paste it. Columns are found by their headings" },
      { name: "Summary", what: "Money in and out by category for 12 months, checked against your balances" },
      { name: "Sorted", what: "Every line with its category, up to 5,000" },
      { name: "Rules", what: "The words that decide each category. Yours win" },
      { name: "Look up", what: "Totals for one name, phone or till number" },
    ],
    limits: [
      "You need your statement as Excel or CSV. If yours is a PDF, Excel 2021 or Microsoft 365 can turn it into a table; older Excel can't.",
      "Safaricom's wording varies, so some lines may need a rule of your own the first time.",
    ],
  },
  {
    slug: "daily-cashbook",
    name: "Daily cashbook",
    summary: "Know what you have in cash, M-Pesa and the bank, every day.",
    description:
      "Add one line each time money comes in or goes out. The running balance shows what should be in the till, on M-Pesa and in the bank, and the summary shows where the money went each month.",
    category: "books",
    priceCents: 0,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Cashbook", what: "1,000 lines, with a running balance for cash, M-Pesa and bank" },
      { name: "Summary", what: "Money in and out by category for 12 months" },
      { name: "Setup", what: "Starting balances and your own categories" },
    ],
  },
  {
    slug: "paye-calculator",
    name: "PAYE and net pay calculator",
    summary: "Gross pay in, net pay out, with every step shown.",
    description:
      "Works out PAYE, NSSF, SHIF and Housing Levy for one employee, and what the employer pays on top. The rates sheet shows each rate, where it comes from and when it was checked.",
    category: "tax",
    priceCents: 0,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Calculator", what: "Payslip, employer's cost and the PAYE steps" },
      { name: "Rates", what: "Every rate and limit used, with its source" },
    ],
  },
  {
    slug: "payroll-register",
    name: "Payroll register with payslips, 2027",
    summary: "A year of pay for up to 50 staff, with payslips.",
    description:
      "Add each person once, then type only what changes each month. The file works out PAYE, NSSF, SHIF and Housing Levy, shows what to pay and by when, and prints payslips three to a page.",
    category: "tax",
    priceCents: 149_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Jan to Dec", what: "One sheet for each month. A raise is typed once, in the month it starts" },
      { name: "Month end", what: "What to pay KRA, NSSF, SHA and your staff, with dates" },
      { name: "Payslips", what: "Ready to print, for the month you pick" },
      { name: "Returns", what: "Each person's figures, in the order of KRA's guide" },
      { name: "P9 figures", what: "One person's year, in the order of KRA's P9 form" },
      { name: "Rates", what: "Every rate for every month, which you can update yourself" },
      { name: "Year", what: "Pay, deductions and the total cost of staff" },
    ],
    limits: [
      "Rates are checked for January 2027. NSSF limits normally change in February: you type the new ones, or download our update free.",
      "For monthly staff who live in Kenya. It doesn't cover casual workers, non-residents, benefits such as a car or housing, disability exemptions, gratuity or lump sums.",
      "Returns shows the figures to copy into KRA's return. It is not KRA's import file.",
    ],
  },
  {
    slug: "retail-shop-pack",
    name: "Shop and hardware pack",
    summary: "Stock, sales, credit customers and profit in one file.",
    description:
      "For a shop that buys in packs and sells in pieces. See what is in stock and what to order, who owes you, what should be in the till, and the real profit after the cost of the stock you sold.",
    category: "packs",
    priceCents: 149_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Products", what: "Up to 300 products, with stock left and an order alert" },
      { name: "Stock in", what: "Deliveries, by the pack or the piece" },
      { name: "Sales", what: "Each sale at its own cost, and stock lost or used" },
      { name: "Price changes", what: "New prices and pack sizes. Past sales keep the old ones" },
      { name: "Customers", what: "Who owes you, their limit, and a reminder to send" },
      { name: "Day end", what: "What should be in the till on any day" },
      { name: "Profit and loss", what: "Sales, cost of stock, costs and profit for 12 months" },
    ],
    limits: ["Made for a shop that is not registered for VAT."],
  },
  {
    slug: "pharmacy-pack",
    name: "Pharmacy and chemist pack",
    summary: "Stock by batch and expiry, sales and suppliers' credit.",
    description:
      "Every delivery carries its batch and expiry date, so you see what will expire in the next 90 days and what it cost you. Track prescription sales by number, what you owe each supplier and when it is due, and your profit.",
    category: "packs",
    priceCents: 199_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Products", what: "Up to 300 items, with who may buy them and an order alert" },
      { name: "Expiring", what: "Batches that expired or soon will, earliest first" },
      { name: "Stock in", what: "Deliveries by batch, with what is left of each" },
      { name: "Sales", what: "Each sale, asking for a prescription number when one is needed" },
      { name: "Price changes", what: "New prices and pack sizes. Past sales keep the old ones" },
      { name: "Suppliers", what: "What you owe, and what is overdue" },
      { name: "Profit and loss", what: "Sales, cost of stock, expired stock and profit for 12 months" },
    ],
    limits: [
      "It doesn't replace your prescription book, poisons book or controlled drugs register.",
      "Made for a chemist that is not registered for VAT.",
    ],
  },
  {
    slug: "clinic-pack",
    name: "Clinic pack",
    summary: "Billing, SHA and insurance claims, supplies and profit.",
    description:
      "See which visits you have not claimed yet, which claims SHA and insurers are slow to pay, and how much they reject. Bill at a different price for each kind of payer, track supplies by expiry date, and work out each clinician's share.",
    category: "packs",
    priceCents: 349_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Visits", what: "One line for each service, by patient number" },
      { name: "Paid later", what: "Balances patients pay on another day" },
      { name: "Price changes", what: "New prices. Past bills keep the old ones" },
      { name: "Claims", what: "What you claimed, what came back, and days waiting" },
      { name: "Claim answers", what: "Each payment or rejection, so a claim can be paid in parts" },
      { name: "Owed to you", what: "Unclaimed, waiting and rejected money for each payer" },
      { name: "Clinicians", what: "What each one billed between two dates, and their share" },
      { name: "Supplies and Expiring", what: "What is in stock, what to order and what to use first" },
      { name: "Profit and loss", what: "Income by kind of service, costs and profit for 12 months" },
    ],
    limits: [
      "It is for billing and stock. It doesn't replace patient records or SHA's own claims system.",
      "Made for a clinic that is not registered for VAT.",
    ],
  },
  {
    slug: "cafe-pack",
    name: "Cafe and restaurant pack",
    summary: "What each dish really costs you, and what is left.",
    description:
      "Type today's market prices and every dish updates: its food cost, what it leaves you, and the price it needs. Then compare what the recipes say you should have used with what you did use.",
    category: "packs",
    priceCents: 299_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Menu", what: "Food cost and profit for up to 80 dishes, and the price that meets your aim" },
      { name: "Recipes and Ingredients", what: "What goes in each dish, at today's prices, less waste" },
      { name: "Price changes", what: "New menu prices. Past sales keep the old ones" },
      { name: "Takings", what: "Cash, M-Pesa, card and delivery apps, checked against dishes sold" },
      { name: "Stock count", what: "What is left at the end of each month, and its value" },
      { name: "Rota", what: "Shifts, hours and pay for a week, ready to print" },
      { name: "Profit and loss", what: "Sales, food cost, costs and profit for 12 months" },
    ],
    limits: ["Made for a business that is not registered for VAT."],
  },
  {
    slug: "landlord-rent-roll",
    name: "Landlord rent roll",
    summary: "Who paid, who owes, and the tax on your rent.",
    description:
      "Rent is charged by itself every month, raises included. Add payments by the account number tenants type on your Paybill, and send a ready-made reminder to anyone behind. Covers deposits, water, repairs and monthly rental income tax.",
    category: "packs",
    priceCents: 199_900,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Rent roll", what: "Each tenant's balance for any month, with a reminder to send" },
      { name: "Tenants", what: "Up to 200 tenants in 10 properties, with deposits" },
      { name: "Rent changes", what: "Each raise and the month it starts. Past months keep the old rent" },
      { name: "Payments", what: "Rent, water and deposits. An M-Pesa code typed twice is caught" },
      { name: "Money", what: "Rent received, costs, units let and arrears for 12 months" },
      { name: "Rental tax", what: "What to pay KRA each month, and by when" },
    ],
    limits: ["The rental tax sheet is for homes, and for landlords who live in Kenya. Shops and offices are taxed differently."],
  },
  {
    slug: "invoice-pack",
    name: "Invoice, quotation and receipt pack",
    summary: "Fill in your business once. Print or send clean documents.",
    description:
      "One-page documents that carry your business name, KRA PIN, Till or Paybill. VAT is added only to the lines you mark, and only if you are registered.",
    category: "forms",
    priceCents: 0,
    version: "1.0",
    updatedOn: "2026-12-30",
    sheets: [
      { name: "Quotation", what: "A price offer, before the work" },
      { name: "Invoice", what: "What the customer owes, and how to pay" },
      { name: "Receipt", what: "Proof of payment, with any balance left" },
      { name: "My business", what: "Your details, typed once" },
    ],
  },
];

export const getProduct = (slug: string): Product | undefined => PRODUCTS.find((p) => p.slug === slug);
export const isFree = (p: Product): boolean => p.priceCents === 0;
export const fileName = (p: Pick<Product, "slug" | "version">): string => `${p.slug}-v${p.version}.xlsx`;

export function formatKes(cents: number): string {
  if (cents === 0) return "Free";
  return `KES ${(cents / 100).toLocaleString("en-KE", { maximumFractionDigits: 0 })}`;
}
