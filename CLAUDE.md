# CLAUDE.md

Excel template store for Kenya: a generator (`templates/`) and a Next.js shop (`src/`). `README.md` says how to run both.

## Rules

- **Prices, versions and slugs live only in `src/lib/catalog.ts`; tax rates only in `templates/rates.ts`; the store's name and contacts only in `src/lib/brand.ts`.** Never take a price from a request.
- **Money is integer cents**, in fields ending `Cents`. M-Pesa takes whole shillings, so prices are multiples of 100.
- **A file is sold only after `pnpm templates` passes in real Excel.** Don't copy files into `private/templates` by hand, and never put them under `public/`.
- **Every template has checks** whose expected figures are worked out apart from its formulas. The PAYE sheet is compared with `calculatePay`, which must never be derived from the sheet.
- **Formulas must work in Excel 2016 and Google Sheets:** no macros, XLOOKUP, FILTER, LET, SUMIFS with a range as its criterion, or `SUMPRODUCT(MAX(…SEARCH(range…)))`, which reads one row. For the first match in a list use `MATCH(1,INDEX(…,0),0)`. To look over several values at once, use a written-out list such as `{1,2,3}` inside `SUMPRODUCT`, never a range.
- **Passing `pnpm test` is not enough for a formula.** HyperFormula treats every formula as an array formula; Excel 2016 doesn't. Only `finish.ps1` shows the difference.
- **Tests and previews cap tables at `TEMPLATE_ROWS` rows** (120). Only `finish.ps1` checks full-length sheets.
- New bigger templates are made from `templates/blocks.ts`: `Table`, `Setup`, `Report`.
- **A change today must not change a past month.** Prices and pack sizes go through `changesTable` and `asOf`, which read the value on the line's own date. Money that moves later gets its own date (`laterCols`, or a sheet of payments). Where a thing can change more than once, such as a rent or a claim paid in parts, give each change a line of its own.
- **A name on Setup can be typed twice.** Add up by `listName` or `listRepeats`, so the second one counts as nothing.
- **`hyperformula` stays at 3.4.0** (GPL-3.0, tests only). Version 4 is proprietary.
- **All payment results go through `settle` in `src/lib/orders.ts`.** It must stay safe to call twice and in any order. Nothing goes from paid back to unpaid. An unclear answer from Safaricom is never a failure: only `PromptRefused` means no prompt was sent. Each callback address carries its payment's id, and no word like "mpesa", which Safaricom may refuse.
- **What the owner must act on goes through `alertOwner`**, in the transaction that made it true, then `deliver`. The sweep sends it again if the email fails.
- **A limit counted from rows needs `takeTurns`**, or two requests at once can both pass it.
- **When raising a version, add the old one to `earlier`** in the catalogue and keep its file. Buyers past their first year still download it.
- **An order's token is its key.** Don't log it or send it to other sites. A database error carries the query's values, so log it through `withoutValues`.
- Tests empty their database, so they use `store_test`, never `store_dev`.

## Commands

`pnpm test`, `pnpm typecheck`, `pnpm lint`, `pnpm build`. After changing `src/lib/db/schema.ts`: `pnpm db:generate`, then `pnpm db:migrate`.
