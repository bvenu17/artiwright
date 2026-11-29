import { absoluteRange } from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { TokenError } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { area } from "./range.js";
import type { Worksheet } from "./sheet.js";

type Init<T> = T extends import("@bufbuild/protobuf").DescMessage ? MessageInitShape<T> : never;
export type PageSetupInit = Init<typeof pb.PageSetupSchema>;
export type ProtectionInit = Init<typeof pb.SheetProtectionSchema>;

/** Paper sizes by name (ST_PaperSize codes). */
export const PAPER_SIZES: Record<string, number> = { letter: 1, legal: 5, tabloid: 3, a3: 8, a4: 9, a5: 11 };

/** How a sheet prints: `sheet.pageSetup({ orientation: "landscape", fitTo: { width: 1 }, repeatRows: "1:1" })`. */
export interface PageSetupInput {
  orientation?: "portrait" | "landscape";
  /** "letter", "legal", "tabloid", "a3", "a4" or "a5". */
  paper?: "letter" | "legal" | "tabloid" | "a3" | "a4" | "a5";
  /** Shrink to this many pages wide and tall; leave one out (or 0) for "as many as needed". */
  fitTo?: { width?: number; height?: number };
  /** Print scale in percent (10–400), when not fitting to pages. */
  scale?: number;
  /** Margins in inches. */
  margins?: {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
    header?: number;
    footer?: number;
  };
  /** The cells to print, e.g. "A1:F40"; null clears it. */
  printArea?: string | null;
  /** Rows repeated at the top of every page, e.g. "1:2"; null clears them. */
  repeatRows?: string | null;
  /** Columns repeated at the left of every page, e.g. "A:A"; null clears them. */
  repeatColumns?: string | null;
  /** Print the cell grid lines. */
  gridLines?: boolean;
  /** Print the row and column headings (1, 2, 3 and A, B, C). */
  headings?: boolean;
  center?: { horizontally?: boolean; vertically?: boolean };
  /** Header and footer, with Excel's codes: "&LQ3 plan&RPage &P of &N". */
  header?: string;
  footer?: string;
}

/** What users can still do on a protected sheet. Selecting cells stays allowed. */
export type ProtectionAllowance =
  | "formatCells"
  | "formatColumns"
  | "formatRows"
  | "insertRows"
  | "insertColumns"
  | "deleteRows"
  | "deleteColumns"
  | "sort"
  | "autoFilter";

export interface ProtectInput {
  /** Asked for when unprotecting in Excel. Excel's sheet password is a light lock, not encryption. */
  password?: string;
  allow?: ProtectionAllowance[];
}

const DEFAULT_MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

/** The page setup with the input's changes; fields the input leaves out stay as they were. */
export function mergePageSetup(base: PageSetupInit | undefined, input: PageSetupInput): PageSetupInit {
  const out: PageSetupInit = { ...(base ?? {}) };
  if (input.orientation) out.orientation = input.orientation;
  if (input.paper) {
    const code = PAPER_SIZES[input.paper];
    if (!code)
      throw new TokenError(
        `pageSetup: paper "${input.paper}" is not one of ${Object.keys(PAPER_SIZES).join(", ")}.`,
        input.paper,
      );
    out.paperSize = code;
  }
  if (input.fitTo) {
    out.fitToWidth = input.fitTo.width ?? 0;
    out.fitToHeight = input.fitTo.height ?? 0;
    out.scale = 0;
  }
  if (input.scale !== undefined) {
    if (!(input.scale >= 10 && input.scale <= 400))
      throw new TokenError("pageSetup: scale is 10 to 400 percent.", String(input.scale));
    out.scale = input.scale;
    out.fitToWidth = undefined;
    out.fitToHeight = undefined;
  }
  if (input.margins) out.margins = { ...DEFAULT_MARGINS, ...(base?.margins ?? {}), ...input.margins };
  if (input.gridLines !== undefined) out.printGridLines = input.gridLines;
  if (input.headings !== undefined) out.printHeadings = input.headings;
  if (input.center?.horizontally !== undefined) out.centerHorizontally = input.center.horizontally;
  if (input.center?.vertically !== undefined) out.centerVertically = input.center.vertically;
  if (input.header !== undefined) out.header = input.header;
  if (input.footer !== undefined) out.footer = input.footer;
  return out;
}

/** Excel's 16-bit sheet password hash, as hex ("CE4B" style). */
export function passwordHash(password: string): string {
  let hash = 0;
  for (let i = password.length - 1; i >= 0; i--) {
    hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff);
    hash ^= password.charCodeAt(i) & 0xff;
  }
  hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff);
  hash ^= password.length;
  hash ^= 0xce4b;
  return hash.toString(16).toUpperCase().padStart(4, "0");
}

/**
 * Sets the sheet's print area and print titles (the workbook's _xlnm names) from pageSetup's input;
 * those left undefined stay as they were, null clears them.
 */
export function setPrintNames(
  sheet: Worksheet,
  input: Pick<PageSetupInput, "printArea" | "repeatRows" | "repeatColumns">,
): void {
  const { printArea, repeatRows, repeatColumns } = input;
  const absolute = (address: string, where: string) => {
    const a = area(address, where);
    return absoluteRange(a);
  };
  if (printArea !== undefined) {
    sheet.workbook.setBuiltInName(
      "_xlnm.Print_Area",
      sheet.name,
      printArea === null ? undefined : `${sheet.refName}!${absolute(printArea, "pageSetup.printArea")}`,
    );
  }
  if (repeatRows !== undefined || repeatColumns !== undefined) {
    const current = printTitles(sheet);
    const rows = repeatRows === undefined ? current.rows : repeatRows;
    const columns = repeatColumns === undefined ? current.columns : repeatColumns;
    const span = (spec: string | null | undefined, kind: "rows" | "columns") => {
      if (!spec) return undefined;
      const [a, b = a] = spec.replace(/\$/g, "").split(":");
      const ok =
        kind === "rows"
          ? /^\d+$/.test(a ?? "") && /^\d+$/.test(b ?? "")
          : /^[A-Za-z]{1,3}$/.test(a ?? "") && /^[A-Za-z]{1,3}$/.test(b ?? "");
      if (!ok)
        throw new TokenError(
          `pageSetup: ${kind === "rows" ? 'repeatRows is rows like "1:2"' : 'repeatColumns is columns like "A:B"'}, not "${spec}".`,
          spec,
        );
      return `${sheet.refName}!$${(a as string).toUpperCase()}:$${(b as string).toUpperCase()}`;
    };
    const parts = [span(columns, "columns"), span(rows, "rows")].filter(Boolean);
    sheet.workbook.setBuiltInName(
      "_xlnm.Print_Titles",
      sheet.name,
      parts.length ? parts.join(",") : undefined,
    );
  }
}

/** The sheet's print setup, as pageSetup() takes it. */
export function printSetupOf(sheet: Worksheet, page: PageSetupInit | undefined): PageSetupInput {
  const p = page ?? {};
  const out: PageSetupInput = {};
  if (p.orientation === "portrait" || p.orientation === "landscape") out.orientation = p.orientation;
  const paper = Object.entries(PAPER_SIZES).find(([, code]) => code === p.paperSize)?.[0];
  if (paper) out.paper = paper as NonNullable<PageSetupInput["paper"]>;
  if (p.fitToWidth !== undefined || p.fitToHeight !== undefined)
    out.fitTo = { width: p.fitToWidth ?? 0, height: p.fitToHeight ?? 0 };
  if (p.scale) out.scale = p.scale;
  if (p.margins) out.margins = { ...p.margins } as NonNullable<PageSetupInput["margins"]>;
  if (p.printGridLines) out.gridLines = true;
  if (p.printHeadings) out.headings = true;
  if (p.centerHorizontally || p.centerVertically)
    out.center = { horizontally: !!p.centerHorizontally, vertically: !!p.centerVertically };
  if (p.header) out.header = p.header;
  if (p.footer) out.footer = p.footer;
  const area = sheet.workbook.builtInName("_xlnm.Print_Area", sheet.name);
  if (area) out.printArea = area.slice(area.lastIndexOf("!") + 1).replace(/\$/g, "");
  const titles = printTitles(sheet);
  if (titles.rows) out.repeatRows = titles.rows;
  if (titles.columns) out.repeatColumns = titles.columns;
  return out;
}

function printTitles(sheet: Worksheet): { rows?: string; columns?: string } {
  const refersTo = sheet.workbook.builtInName("_xlnm.Print_Titles", sheet.name) ?? "";
  const out: { rows?: string; columns?: string } = {};
  for (const part of refersTo.split(",")) {
    const span = part.slice(part.lastIndexOf("!") + 1).replace(/\$/g, "");
    if (/^\d+:\d+$/.test(span)) out.rows = span;
    else if (/^[A-Z]+:[A-Z]+$/i.test(span)) out.columns = span;
  }
  return out;
}

export function protectionOf(input: ProtectInput): ProtectionInit {
  const out: ProtectionInit = {};
  if (input.password) out.passwordHash = passwordHash(input.password);
  for (const a of input.allow ?? []) (out as Record<string, unknown>)[a] = true;
  return out;
}
