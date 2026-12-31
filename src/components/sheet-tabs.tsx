"use client";

import { useId, useState } from "react";
import type { SheetPreview } from "@/lib/previews";
import { Sheet } from "./sheet";

/** A look inside the file, with the sheets as tabs along the bottom like Excel. */
export function SheetTabs({ sheets }: { sheets: SheetPreview[] }) {
  const [open, setOpen] = useState(0);
  const id = useId();
  const move = (e: React.KeyboardEvent) => {
    const step = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
    if (!step) return;
    const next = (open + step + sheets.length) % sheets.length;
    setOpen(next);
    document.getElementById(`${id}-tab-${next}`)?.focus();
  };
  return (
    <div className="overflow-hidden rounded-md border border-line">
      <div id={`${id}-panel`} role="tabpanel" aria-labelledby={`${id}-tab-${open}`} tabIndex={0} className="h-[26rem] overflow-auto bg-white">
        <Sheet sheet={sheets[open]} />
      </div>
      <div role="tablist" aria-label="Sheets in this file" onKeyDown={move} className="flex overflow-x-auto border-t border-line bg-[#eef2f0] text-sm">
        {sheets.map((s, i) => (
          <button
            key={s.name}
            id={`${id}-tab-${i}`}
            role="tab"
            aria-selected={i === open}
            aria-controls={`${id}-panel`}
            tabIndex={i === open ? 0 : -1}
            onClick={() => setOpen(i)}
            className={`-outline-offset-3 px-4 py-2.5 whitespace-nowrap ${i === open ? "border-b-3 border-brand bg-white font-bold text-brand" : "text-muted hover:bg-white"}`}
          >
            {s.name}
          </button>
        ))}
      </div>
    </div>
  );
}
