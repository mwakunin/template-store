// The two shared formulas that are hardest to check by eye, compared with a plain
// day-by-day simulation on random stock and random price changes.
import { expect, it } from "vitest";
import { asOf, batchCols, changesTable, drawExpiring, expiringTable, Setup, startField, Table, workingCol, type Line } from "./blocks";
import { open } from "./engine";
import { day, newWorkbook } from "./kit";

/** The same numbers every run, so a failure can be repeated. */
function dice(seed: number) {
  let s = seed;
  return (n: number) => { s = (s * 1_103_515_245 + 12_345) % 2_147_483_648; return Math.floor((s / 2_147_483_648) * n); };
}
const ITEMS = ["A", "B", "C", "D", "E", "F"];
const on = (n: number) => day(2027, 1, 1 + n);
const ROWS = 60;

function batchBook(seed: number, items: string[]) {
  const roll = dice(seed);
  // Few days and few expiry dates, so ties and shortages happen often.
  const stock = Array.from({ length: ROWS }, () => ({ date: on(roll(30)), item: items[roll(items.length)], units: 1 + roll(9), expiry: on(100 + roll(12)) }));
  const out = Array.from({ length: ROWS }, () => ({ date: on(roll(32)), item: items[roll(items.length)], qty: 1 + roll(8) }));
  const gone: Table = new Table("Out", ROWS, [
    { key: "date", label: "Date", width: 10, kind: "date" }, { key: "item", label: "Item", width: 10, kind: "text" }, { key: "qty", label: "Out", width: 10, kind: "count" },
  ]);
  const sum = (r: number, more = "") => `SUMIFS(${gone.all("qty")},${gone.all("item")},${came.at("item", r)}${more})`;
  const batches = batchCols(() => came, { all: (r) => sum(r), before: (r, d) => sum(r, `,${gone.all("date")},"<"&${d}`) }, "46000", "0");
  const came: Table = new Table("In", ROWS, [
    { key: "date", label: "Date", width: 10, kind: "date" }, { key: "item", label: "Item", width: 10, kind: "text" },
    { key: "units", label: "In", width: 10, kind: "count" }, { key: "expiry", label: "Expiry", width: 10, kind: "date" },
    batches.remain, ...batches.hidden,
  ]);
  const wb = newWorkbook();
  came.draw(wb, { title: "In", hint: "", data: stock as Line[] });
  gone.draw(wb, { title: "Out", hint: "", data: out as Line[] });

  // Each day: deliveries first, then what went out, from the earliest expiry on the shelf.
  const left = stock.map((s) => ({ ...s, left: s.units, here: false }));
  let short = false;
  for (let d = 0; d < 32; d++) {
    left.filter((b) => +b.date === +on(d)).forEach((b) => { b.here = true; });
    for (const o of out.filter((x) => +x.date === +on(d))) {
      let need = o.qty;
      const shelf = left.filter((b) => b.here && b.item === o.item).sort((a, b) => +a.expiry - +b.expiry || left.indexOf(a) - left.indexOf(b));
      for (const b of shelf) { const take = Math.min(need, b.left); b.left -= take; need -= take; }
      if (need > 0) { short = true; o.qty -= need; }
    }
  }
  // More went out than there was: take that part off the sheet too. "Fix this" reports it in the packs.
  if (short) out.forEach((o, i) => { wb.getWorksheet("Out")!.getCell(gone.cell("qty", i + 1).cell).value = o.qty; });
  const book = open(wb);
  const col = came.letter("remain").charCodeAt(0) - 64;
  return { want: left.map((b) => b.left), got: left.map((_, i) => book.value("In", 5 + i, col)), errors: book.errors(), jumps: stock.some((b, i) => stock.some((c, j) => i !== j && b.item === c.item && +c.date < +b.date && +c.expiry > +b.expiry)) };
}

it("what is left of each batch agrees with using up the shelf day by day", () => {
  // With one or two items each has more than 12 deliveries, which the formula treats apart.
  for (let seed = 1; seed <= 6; seed++) {
    const { want, got, errors, jumps } = batchBook(seed, ITEMS.slice(0, seed % 3 === 0 ? 2 : seed % 3 === 1 ? 6 : 1));
    expect(errors).toEqual([]);
    expect(jumps).toBe(true); // or the hard part of the formula wasn't tried
    expect(got, `seed ${seed}`).toEqual(want);
  }
});

it("the totals over the expiring list count every batch, even those it has no room for", async () => {
  const batches: Table = new Table("In", 120, [
    { key: "item", label: "Item", width: 10, kind: "text" }, { key: "batch", label: "Batch", width: 10, kind: "code" }, { key: "expiry", label: "Expiry", width: 10, kind: "date" },
    { key: "remain", label: "Left", width: 10, kind: "count" }, { key: "each", label: "Each", width: 10, kind: "money" }, { key: "soon", label: "Soon", width: 10, kind: "count" }, { key: "rank", label: "Rank", width: 10, kind: "count" },
  ]);
  const wb = newWorkbook();
  // 101 that expired by day 9, 9 that expire after it, and 10 that are not close.
  batches.draw(wb, { title: "In", hint: "", data: Array.from({ length: 120 }, (_, i) => ({ item: "A", batch: `B${i}`, expiry: on(i < 101 ? 9 : 20), remain: 2, each: 5, soon: i < 110 ? 1 : 0, rank: i < 110 ? i + 1 : 0 })) });
  const today = String((+on(9) - Date.UTC(1899, 11, 30)) / 86_400_000);
  const list = expiringTable(() => batches, today, "Take off the shelf");
  await drawExpiring(wb, list, batches, today, "90");
  expect(open(wb).value("Expiring", 3, 2)).toBe("Expired: KES 1,010.  Expiring in the next 90 days: KES 90.  There are more than the 100 shown.");
});

it("a price is the last one that started on or before the day", () => {
  const roll = dice(7);
  const setup = new Setup([startField()]);
  const list = (): string => "'Asked'!$C$5:$C$64";
  const changes = changesTable(setup, { label: "Item", list, from: "Asked", values: [{ key: "price", label: "Price", kind: "money" }, { key: "per", label: "Per", kind: "count" }] });
  const rows = Array.from({ length: ROWS }, () => ({
    date: on(roll(12)), item: ITEMS[roll(ITEMS.length)], price: roll(3) ? 10 + roll(90) : undefined, per: roll(3) ? 1 + roll(20) : undefined,
  }));
  const asked: Table = new Table("Asked", ROWS, [
    { key: "date", label: "Date", width: 10, kind: "date" }, { key: "item", label: "Item", width: 10, kind: "text" },
    ...["price", "per"].map((k) => workingCol(k, (r) => asOf(changes, k, asked.at("item", r), asked.at("date", r), "-1"))),
  ]);
  const questions = Array.from({ length: ROWS }, () => ({ date: on(roll(14)), item: ITEMS[roll(ITEMS.length)] }));
  const wb = newWorkbook();
  asked.draw(wb, { title: "Asked", hint: "", data: questions as Line[] });
  changes.draw(wb, { title: "Price changes", hint: "", data: rows as Line[] });
  // changesTable reads the year from Setup.
  wb.addWorksheet("Setup").getCell("C4").value = on(0);
  const book = open(wb);
  questions.forEach((q, i) => (["price", "per"] as const).forEach((k, c) => {
    const held = rows.filter((x) => x.item === q.item && +x.date <= +q.date && x[k] !== undefined);
    // Of two on the same day, the lower line counts.
    const last = held.reduce<(typeof rows)[number] | undefined>((best, x) => (!best || +x.date >= +best.date ? x : best), undefined);
    expect(book.value("Asked", 5 + i, 4 + c), `line ${i + 1}, ${k}`).toBe(last?.[k] ?? -1);
  }));
});
