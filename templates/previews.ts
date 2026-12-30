// Step 2 of `pnpm templates`: the pictures the store shows, drawn from the
// filled-in templates. Only the top of a sheet is shown, so short tables will do.
import { writeFileSync } from "node:fs";
import path from "node:path";
import type { SheetPreview } from "./preview";

process.env.TEMPLATE_ROWS = "120"; // must be set before the templates load
const { TEMPLATES } = await import("./index");
const { previewSheet } = await import("./preview");

const previews: Record<string, SheetPreview[]> = {};
for (const t of TEMPLATES) previews[t.slug] = previewSheet(await t.build({ demo: true, version: "preview" }), t.preview);
writeFileSync(path.join(import.meta.dirname, "..", "src", "generated", "previews.json"), JSON.stringify(previews));
console.log(`Drew previews for ${TEMPLATES.length} templates`);
