import { expect, test } from "vitest";
import { TEMPLATES } from "../../templates";
import previews from "../generated/previews.json";
import { PRODUCTS } from "./catalog";
import { outcomeFor, timestamp } from "./mpesa/client";
import { normalizePhone } from "./mpesa/phone";

test("every product has a generator and a preview, and nothing is left over", () => {
  const slugs = PRODUCTS.map((p) => p.slug).sort();
  expect(TEMPLATES.map((t) => t.slug).sort()).toEqual(slugs);
  expect(Object.keys(previews).sort()).toEqual(slugs);
});

test("prices are whole shillings, because M-Pesa takes no cents", () => {
  for (const p of PRODUCTS) expect(p.priceCents % 100, p.slug).toBe(0);
});

test("phone numbers", () => {
  for (const ok of ["0712345678", "+254 712 345 678", "254712345678", "712345678", "0712-345-678"]) expect(normalizePhone(ok)).toBe("254712345678");
  expect(normalizePhone("0110123456")).toBe("254110123456");
  for (const bad of ["", "071234567", "07123456789", "0812345678", "+255712345678", "0712abc678"]) expect(normalizePhone(bad), bad).toBeNull();
});

test("an unclear answer from Safaricom is never read as a failure", () => {
  expect(outcomeFor(NaN, "")).toEqual({ state: "unknown" });
  expect(outcomeFor(4999, "processing")).toEqual({ state: "unknown" });
  expect(outcomeFor(1032, "")).toMatchObject({ state: "cancelled" });
  expect(outcomeFor(1, "")).toMatchObject({ state: "failed" });
});

test("M-Pesa timestamps use Kenyan time", () => {
  expect(timestamp(new Date("2026-12-31T22:30:05Z"))).toBe("20270101013005");
});
