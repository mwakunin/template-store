import type { SheetPreview } from "../../templates/preview";
import data from "@/generated/previews.json";

export type { SheetPreview };
export const previewsFor = (slug: string): SheetPreview[] => (data as Record<string, SheetPreview[]>)[slug] ?? [];
