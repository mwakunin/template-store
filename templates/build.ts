// Step 1 of `pnpm templates`: writes each template twice (blank, and filled in
// with a made-up business) and lists the checks that finish.ps1 runs in Excel.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileName, getProduct } from "../src/lib/catalog";
import { TEMPLATES } from "./index";

const root = path.join(import.meta.dirname, "..");
const out = path.join(import.meta.dirname, "out");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

const jobs = await Promise.all(TEMPLATES.map(async (t) => {
  const product = getProduct(t.slug);
  if (!product) throw new Error(`${t.slug} is not in src/lib/catalog.ts`);
  const blank = path.join(out, `${t.slug}.xlsx`);
  const demo = path.join(out, `${t.slug}-demo.xlsx`);
  await (await t.build({ demo: false, version: product.version })).xlsx.writeFile(blank);
  await (await t.build({ demo: true, version: product.version })).xlsx.writeFile(demo);
  return {
    slug: t.slug,
    blank,
    demo,
    final: path.join(root, "private", "templates", fileName(product)),
    checks: t.checks,
    demoChecks: t.demoChecks,
  };
}));

writeFileSync(path.join(out, "jobs.json"), JSON.stringify(jobs, null, 2));
console.log(`Wrote ${jobs.length} templates to templates/out`);
