import type { FileKind } from "@/lib/labels";
import { FileIcon, type LucideIcon, PresentationIcon, SheetIcon } from "lucide-react";

/** Office colors: orange for decks, green for workbooks. */
export const FILE_STYLE: Record<FileKind, { Icon: LucideIcon; tile: string; page: string }> = {
  deck: { Icon: PresentationIcon, tile: "bg-deck-soft text-deck", page: "slide" },
  workbook: { Icon: SheetIcon, tile: "bg-sheet-soft text-sheet", page: "sheet" },
  file: { Icon: FileIcon, tile: "bg-secondary text-muted-foreground", page: "page" },
};
