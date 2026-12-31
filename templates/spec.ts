import { expect, test } from "vitest";
import { open } from "./engine";
import type { Template } from "./kit";

/** Every template passes the same tests. Each has its own file so they run side by side. */
export function testTemplate(t: Template): void {
  test("the blank file has no errors and passes its checks", async () => {
    const book = open(await t.build({ demo: false, version: "test" }));
    expect(book.errors()).toEqual([]);
    for (const check of t.checks) expect(book.run(check), check.name).toEqual([]);
    expect(book.errors()).toEqual([]);
  });

  test("the demo file has no errors and its totals match a separate sum", async () => {
    const wb = await t.build({ demo: true, version: "test" });
    const book = open(wb);
    expect(book.errors()).toEqual([]);
    for (const check of t.demoChecks) expect(book.run(check), check.name).toEqual([]);
    for (const name of t.preview) expect(wb.getWorksheet(name), name).toBeDefined();
  });
}
