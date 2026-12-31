# Template store

Excel templates for Kenyan businesses, and the website that sells them by M-Pesa.
"Template Store" is a working name: change it in `src/lib/brand.ts`.

## Run it on your computer

Needs Node, pnpm and Docker.

```sh
pnpm install
cp .env.example .env.local   # then fill in the three secrets, as the file explains
pnpm db:up                   # the store's own database, on port 5440
pnpm db:migrate
pnpm templates               # makes the Excel files (Windows, with Excel's licence accepted)
pnpm dev                     # http://localhost:3020
```

M-Pesa is a pretend one on your computer. The last digit of the phone number picks
the ending: `1` cancels, `2` fails, anything else pays after a few seconds.

## The templates

| Template | Price | Code |
|---|---|---|
| Bookkeeping and monthly profit and loss | KES 999 | `templates/monthly-books.ts` |
| M-Pesa statement analyser | KES 999 | `templates/mpesa-statement.ts` |
| Payroll register with payslips, 2027 | KES 1,499 | `templates/payroll.ts` |
| Shop and hardware pack | KES 1,499 | `templates/shop.ts` |
| Pharmacy and chemist pack | KES 1,999 | `templates/shop.ts` |
| Clinic pack | KES 3,499 | `templates/clinic.ts` |
| Cafe and restaurant pack | KES 2,999 | `templates/cafe.ts` |
| Landlord rent roll | KES 1,999 | `templates/landlord.ts` |
| Daily cashbook | Free | `templates/cashbook.ts` |
| PAYE and net pay calculator | Free | `templates/paye-calculator.ts` |
| Invoice, quotation and receipt pack | Free | `templates/invoice-pack.ts` |

Prices here are a copy. The store reads `src/lib/catalog.ts`.

`pnpm templates` has three steps:

1. `build.ts` writes every file to `templates/out`. The ones ending in `-demo` are
   filled in with a made-up business.
2. `previews.ts` draws the pictures of the sheets that the store shows.
3. `finish.ps1` opens each file in real Excel, looks for formula errors and runs its
   checks. Only a file that passes goes to `private/templates`, which is what the
   store sells.

To check just some of them in Excel, run
`powershell -File templates/finish.ps1 -Only clinic-pack,cafe-pack` after step 1.

`pnpm test` runs the same checks without Excel, on tables cut to 120 rows to be quick.

**To add a template:** copy the closest one in `templates/` (`blocks.ts` has the tables,
setup sheet and monthly report the bigger ones are made of), add it to
`templates/index.ts` and `src/lib/catalog.ts`, give it a test file like the others,
and run `pnpm templates`.

**When a tax rate changes:** edit `templates/rates.ts`. In `src/lib/catalog.ts`, copy
the old `version` and `updatedOn` of each template that uses it into `earlier`, then
raise them. Run `pnpm templates`. Buyers from the last 12 months get the new version
from "Get my downloads". Older buyers keep theirs, so never delete old files from
`private/templates`.

## Looking after orders

```sh
pnpm orders list                            # the last 30 orders
pnpm orders confirm TS-00012 TLU4AB12CD     # a till payment you found on your statement
pnpm --silent orders csv > sales.csv        # paid sales, for issuing eTIMS invoices
```

## Before selling for real

- [ ] Pick a name, and set it with the support email and WhatsApp number in `src/lib/brand.ts`. Buyers see all three.
- [ ] Set `APP_URL` to the site's public `https://` address. Download emails and Safaricom's payment messages both go there, so the store won't start in production without it. Keep words like "mpesa" and "safaricom" out of the domain: Safaricom may refuse to send messages to such an address.
- [ ] Get a till, a Daraja app and Safaricom's go-live approval. Set `MPESA_ENV=production`, the M-Pesa keys, the passkey and the shortcode. The store won't start without them.
- [ ] Set up Resend with your own domain. The store won't start in production without it.
- [ ] Set `OWNER_EMAIL` to an inbox you read every day. Till payments to check and buyers who paid twice are sent there. The store won't start in production without it.
- [ ] Buy a template yourself with real M-Pesa money. Check that the file opens and the email arrives.
- [ ] Have a scheduler call `POST /api/cron/sweep` every 5 minutes, with `Authorization: Bearer <CRON_SECRET>`. It finds payments whose confirmation got lost, and sends you any email that failed.
- [ ] Host it where work can go on after a page has answered, because "Get my downloads" sends its email then. Vercel does this. On Cloud Run, choose instance-based billing.
- [ ] Issue an eTIMS invoice for every sale. The store does not do this yet: use the CSV above.
- [ ] Read the licence, refund and privacy pages. They are drafts.
- [ ] Check whether you must register with the Data Protection Commissioner.
- [ ] Open each template in Google Sheets and on a phone. Only Excel is tested here.
- [ ] Try the M-Pesa analyser with real phone, till and paybill statements. Safaricom publishes no fixed layout, so its rules have only met made-up lines.
- [ ] Confirm SHIF's KES 300 minimum with SHA, and update the NSSF limits when the February 2027 ones are published.
- [ ] Ask an accountant whether NSSF is due on overtime and bonuses, and whether Housing Levy is due on overtime. The payroll file charges all three. `templates/rates.ts` has the sources.
