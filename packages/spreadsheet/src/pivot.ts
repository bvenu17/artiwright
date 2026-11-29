/**
 * Pivot tables: groups a source range's rows by row and column fields, aggregates value fields, lays
 * the result out the way Excel's compact form does, and writes the cache and table XML Excel reads.
 */
import { type Scalar, isError } from "@artiwright/formula";
import { TokenError } from "@artiwright/tokens";

export type PivotFunction =
  | "sum"
  | "count"
  | "average"
  | "max"
  | "min"
  | "product"
  | "countNums"
  | "stdDev"
  | "stdDevp"
  | "var"
  | "varp";

export interface PivotValueInput {
  /** The source column (by its header). */
  field: string;
  /** How values combine. Default: sum for numbers, count otherwise. */
  function?: PivotFunction;
  /** Header shown for the values, e.g. "Total sales". Default "Sum of Sales". */
  name?: string;
  /**
   * How Excel shows the values: one of Excel's built-in formats, "0", "0.00", "#,##0", "#,##0.00",
   * "0%" or "0.00%". Default: General.
   */
  numberFormat?: string;
}

/** Excel's built-in number formats a pivot value field can use, by their fixed ids. */
export const PIVOT_NUMBER_FORMATS: Record<string, number> = {
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 9,
  "0.00%": 10,
};

export interface PivotOptions {
  /** Top-left cell of the pivot table on this sheet (report filters go above it). */
  at: string;
  /** Fields whose items become rows (outermost first). */
  rows: string | string[];
  /** A field whose items become columns. */
  columns?: string | string[];
  /** Fields to aggregate. */
  values: string | PivotValueInput | Array<string | PivotValueInput>;
  /** Report filter fields, shown above the table (all items included). */
  filters?: string | string[];
  name?: string;
  /** Excel pivot style. Default "PivotStyleLight16". */
  style?: string;
}

/** The laid-out pivot table: cells to write and where its parts are, for previews. */
export interface PivotLayout {
  name: string;
  /** Output values, top-left at `top`/`left` (filter area included). */
  cells: Scalar[][];
  top: number;
  left: number;
  /** Rows of the table (relative to `top`) that are headers, outer items and the grand total. */
  headerRows: number[];
  boldRows: number[];
  totalRow: number;
  /** Label indent (levels) of each body row, by relative row. */
  indents: Map<number, number>;
  /** Number format of each column's values, by column offset from `left` (the labels are 0). */
  valueFormats: Array<string | undefined>;
  /** Table area (excluding filters), A1. */
  location: string;
  tableXml: string;
  cacheXml: string;
  recordsXml: string;
}

const LABELS: Record<PivotFunction, string> = {
  sum: "Sum",
  count: "Count",
  average: "Average",
  max: "Max",
  min: "Min",
  product: "Product",
  countNums: "Count",
  stdDev: "StdDev",
  stdDevp: "StdDevp",
  var: "Var",
  varp: "Varp",
};

const list = (v: string | string[] | undefined): string[] =>
  v === undefined ? [] : Array.isArray(v) ? v : [v];

const esc = (s: string) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const num = (n: number) => (Number.isInteger(n) ? String(n) : String(Number(n.toPrecision(15))));

type Key = string | number | null;

/** A field's distinct values, sorted as Excel sorts new pivot items: numbers, then text, blank last. */
function sortedItems(values: Key[]): Key[] {
  const seen = new Map<string, Key>();
  for (const v of values) seen.set(keyOf(v), v);
  return [...seen.values()].sort((a, b) => {
    if (a === null) return b === null ? 0 : 1;
    if (b === null) return -1;
    if (typeof a === "number" && typeof b === "number") return a - b;
    if (typeof a === "number") return -1;
    if (typeof b === "number") return 1;
    return a.localeCompare(b, undefined, { sensitivity: "base" });
  });
}

const keyOf = (v: Key) => (v === null ? "\u0000" : typeof v === "number" ? `n${v}` : `s${v.toLowerCase()}`);

function cellKey(v: Scalar): Key {
  if (v === null || v === "") return null;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (isError(v)) return v.code;
  return String(v);
}

function aggregate(fn: PivotFunction, values: Scalar[]): number | null {
  const nums = values.filter((v): v is number => typeof v === "number");
  const n = nums.length;
  const mean = n ? nums.reduce((s, x) => s + x, 0) / n : 0;
  const squares = nums.reduce((s, x) => s + (x - mean) ** 2, 0);
  switch (fn) {
    case "count":
      return values.filter((v) => v !== null && v !== "").length || null;
    case "countNums":
      return n || null;
    case "sum":
      return n ? nums.reduce((s, x) => s + x, 0) : null;
    case "average":
      return n ? mean : null;
    case "max":
      return n ? Math.max(...nums) : null;
    case "min":
      return n ? Math.min(...nums) : null;
    case "product":
      return n ? nums.reduce((s, x) => s * x, 1) : null;
    case "stdDev":
      return n > 1 ? Math.sqrt(squares / (n - 1)) : null;
    case "stdDevp":
      return n ? Math.sqrt(squares / n) : null;
    case "var":
      return n > 1 ? squares / (n - 1) : null;
    case "varp":
      return n ? squares / n : null;
  }
}

interface Node {
  path: Key[];
  rows: number[];
  children: Node[];
}

/** Lays out a pivot table over `grid` (first row the field names) and builds its parts' XML. */
export function buildPivot(
  grid: Scalar[][],
  source: { sheet: string; ref: string } | { table: string },
  options: PivotOptions,
  at: { row: number; column: number },
  name: string,
  cellName: (row: number, column: number) => string,
): PivotLayout {
  const where = "pivots.add";
  const header = (grid[0] ?? []).map((h) => (h === null ? "" : String(h).trim()));
  if (header.length === 0 || grid.length < 2) {
    throw new TokenError(`${where}: the source needs a header row and at least one row of data.`, "source");
  }
  header.forEach((h, i) => {
    if (!h) throw new TokenError(`${where}: column ${i + 1} of the source has no header.`, "source");
    if (header.indexOf(h) !== i) throw new TokenError(`${where}: two source columns are named "${h}".`, h);
  });
  const field = (f: string, role: string) => {
    const i = header.findIndex((h) => h.toLowerCase() === f.toLowerCase());
    if (i < 0) {
      throw new TokenError(
        `${where}: ${role} field "${f}" is not a column of the source (${header.join(", ")}).`,
        f,
      );
    }
    return i;
  };
  const rowFields = list(options.rows).map((f) => field(f, "row"));
  const colFields = list(options.columns).map((f) => field(f, "column"));
  const pageFields = list(options.filters).map((f) => field(f, "filter"));
  const body = grid.slice(1);
  const valueInputs = (Array.isArray(options.values) ? options.values : [options.values]).map((v) =>
    typeof v === "string" ? { field: v } : v,
  );
  if (rowFields.length === 0) throw new TokenError(`${where}: give at least one row field.`, "rows");
  if (valueInputs.length === 0) throw new TokenError(`${where}: give at least one value field.`, "values");
  if (colFields.length > 1) throw new TokenError(`${where}: use one column field.`, "columns");
  if (colFields.length > 0 && valueInputs.length > 1) {
    throw new TokenError(
      `${where}: with a column field, give one value field (or make another pivot).`,
      "values",
    );
  }
  const axis = new Set([...rowFields, ...colFields, ...pageFields]);
  if (axis.size !== rowFields.length + colFields.length + pageFields.length) {
    throw new TokenError(`${where}: a field can be in only one of rows, columns and filters.`, "rows");
  }
  const dataFields = valueInputs.map((v) => {
    const fld = field(v.field, "value");
    const numeric = body.some((r) => typeof r[fld] === "number");
    const fn: PivotFunction = v.function ?? (numeric ? "sum" : "count");
    const format = v.numberFormat;
    if (format !== undefined && PIVOT_NUMBER_FORMATS[format] === undefined) {
      throw new TokenError(
        `${where}: numberFormat "${format}" isn't one of Excel's built-in formats a pivot can use: ${Object.keys(PIVOT_NUMBER_FORMATS).join(", ")}.`,
        format,
      );
    }
    return { fld, fn, name: v.name ?? `${LABELS[fn]} of ${header[fld]}`, format };
  });

  // ---------------------------------------------------------------- cache
  const keys = body.map((r) => header.map((_, j) => cellKey(r[j] ?? null)));
  const fieldInfo = header.map((h, j) => {
    const column = keys.map((k) => k[j] ?? null);
    const hasText = column.some((v) => typeof v === "string");
    const numbers = column.filter((v): v is number => typeof v === "number");
    const blank = column.some((v) => v === null);
    const enumerated = axis.has(j) || hasText;
    const items = enumerated ? sortedItems(column) : [];
    // Shared items keep the order they appear in; pivot items list them in sorted order.
    const shared: Key[] = [];
    const sharedIndex = new Map<string, number>();
    if (enumerated)
      for (const v of column) {
        const k = keyOf(v);
        if (!sharedIndex.has(k)) {
          sharedIndex.set(k, shared.length);
          shared.push(v);
        }
      }
    return { name: h, hasText, numbers, blank, enumerated, items, shared, sharedIndex };
  });

  const cacheFields = fieldInfo
    .map((f) => {
      const attrs: string[] = [];
      if (f.numbers.length > 0) {
        if (f.hasText) attrs.push('containsMixedTypes="1"');
        else attrs.push('containsSemiMixedTypes="0"', 'containsString="0"');
        attrs.push('containsNumber="1"');
        if (f.numbers.every(Number.isInteger)) attrs.push('containsInteger="1"');
        attrs.push(`minValue="${num(Math.min(...f.numbers))}"`, `maxValue="${num(Math.max(...f.numbers))}"`);
      }
      if (f.blank) attrs.push('containsBlank="1"');
      if (!f.enumerated)
        return `<cacheField name="${esc(f.name)}" numFmtId="0"><sharedItems ${attrs.join(" ")}/></cacheField>`;
      const items = f.shared
        .map((v) =>
          v === null ? "<m/>" : typeof v === "number" ? `<n v="${num(v)}"/>` : `<s v="${esc(v)}"/>`,
        )
        .join("");
      return `<cacheField name="${esc(f.name)}" numFmtId="0"><sharedItems${attrs.length ? ` ${attrs.join(" ")}` : ""} count="${f.shared.length}">${items}</sharedItems></cacheField>`;
    })
    .join("");
  const sourceXml =
    "table" in source
      ? `<worksheetSource name="${esc(source.table)}"/>`
      : `<worksheetSource ref="${source.ref}" sheet="${esc(source.sheet)}"/>`;
  const cacheXml = [
    XML,
    `<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${REL}" r:id="{records}" refreshOnLoad="1" refreshedBy="Artiwright" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${body.length}">`,
    `<cacheSource type="worksheet">${sourceXml}</cacheSource>`,
    `<cacheFields count="${header.length}">${cacheFields}</cacheFields>`,
    "</pivotCacheDefinition>",
  ].join("");
  const records = keys
    .map(
      (k) =>
        `<r>${k
          .map((v, j) => {
            const f = fieldInfo[j];
            if (f?.enumerated) return `<x v="${f.sharedIndex.get(keyOf(v)) ?? 0}"/>`;
            return v === null ? "<m/>" : typeof v === "number" ? `<n v="${num(v)}"/>` : `<s v="${esc(v)}"/>`;
          })
          .join("")}</r>`,
    )
    .join("");
  const recordsXml = `${XML}<pivotCacheRecords xmlns="${MAIN}" xmlns:r="${REL}" count="${body.length}">${records}</pivotCacheRecords>`;

  // ---------------------------------------------------------------- layout
  const itemIndex = (j: number, v: Key) =>
    (fieldInfo[j]?.items ?? []).findIndex((x) => keyOf(x) === keyOf(v));
  const build = (rows: number[], depth: number, path: Key[]): Node[] => {
    if (depth >= rowFields.length) return [];
    const j = rowFields[depth] as number;
    return (fieldInfo[j]?.items ?? [])
      .map((item) => {
        const mine = rows.filter((r) => keyOf(keys[r]?.[j] ?? null) === keyOf(item));
        return { path: [...path, item], rows: mine, children: build(mine, depth + 1, [...path, item]) };
      })
      .filter((n) => n.rows.length > 0);
  };
  const all = body.map((_, i) => i);
  const tree = build(all, 0, []);
  const colField = colFields[0];
  const colKeys: Key[] = colField === undefined ? [] : (fieldInfo[colField]?.items ?? []);
  const label = (v: Key) => (v === null ? "(blank)" : v);
  const totalOf = (rows: number[], col: Key | undefined, d: (typeof dataFields)[number]) => {
    const picked =
      colField === undefined || col === undefined
        ? rows
        : rows.filter((r) => keyOf(keys[r]?.[colField] ?? null) === keyOf(col));
    return aggregate(
      d.fn,
      picked.map((r) => body[r]?.[d.fld] ?? null),
    );
  };
  const rowValues = (rows: number[]): Scalar[] =>
    colField === undefined
      ? dataFields.map((d) => totalOf(rows, undefined, d))
      : [
          ...colKeys.map((c) => totalOf(rows, c, dataFields[0] as (typeof dataFields)[number])),
          totalOf(rows, undefined, dataFields[0] as (typeof dataFields)[number]),
        ];

  const table: Scalar[][] = [];
  const headerRows: number[] = [];
  const boldRows: number[] = [];
  const indents = new Map<number, number>();
  if (colField !== undefined) {
    table.push([dataFields[0]?.name ?? "", "Column Labels", ...colKeys.slice(1).map(() => null), null]);
    table.push(["Row Labels", ...colKeys.map(label), "Grand Total"]);
    headerRows.push(0, 1);
  } else if (dataFields.length > 1) {
    // Several values: Excel puts them under a "Values" caption.
    table.push([null, "Values", ...dataFields.slice(1).map(() => null)]);
    table.push(["Row Labels", ...dataFields.map((d) => d.name)]);
    headerRows.push(0, 1);
  } else {
    table.push(["Row Labels", ...dataFields.map((d) => d.name)]);
    headerRows.push(0);
  }
  const rowItems: string[] = [];
  const walk = (nodes: Node[], depth: number) => {
    for (const node of nodes) {
      const at = table.length;
      table.push([label(node.path[depth] ?? null), ...rowValues(node.rows)]);
      if (depth > 0) indents.set(at, depth);
      if (node.children.length > 0) boldRows.push(at);
      const x = itemIndex(rowFields[depth] as number, node.path[depth] ?? null);
      rowItems.push(`<i${depth > 0 ? ` r="${depth}"` : ""}>${x > 0 ? `<x v="${x}"/>` : "<x/>"}</i>`);
      walk(node.children, depth + 1);
    }
  };
  walk(tree, 0);
  const totalRow = table.length;
  table.push(["Grand Total", ...rowValues(all)]);
  boldRows.push(totalRow);
  rowItems.push('<i t="grand"><x/></i>');

  const width = Math.max(...table.map((r) => r.length));
  const filterRows: Scalar[][] = pageFields.map((j) => [header[j] ?? "", "(All)"]);
  const offset = filterRows.length ? filterRows.length + 1 : 0;
  const cells = [...filterRows, ...(offset ? [[]] : []), ...table].map((r) => [
    ...r,
    ...Array<Scalar>(Math.max(0, width - r.length)).fill(null),
  ]);
  const top = at.row;
  const tableTop = top + offset;
  const location = `${cellName(tableTop, at.column)}:${cellName(tableTop + table.length - 1, at.column + width - 1)}`;

  // ---------------------------------------------------------------- table XML
  const pivotFields = header
    .map((_, j) => {
      const f = fieldInfo[j];
      const role = rowFields.includes(j)
        ? "axisRow"
        : colFields.includes(j)
          ? "axisCol"
          : pageFields.includes(j)
            ? "axisPage"
            : undefined;
      const data = dataFields.some((d) => d.fld === j) ? ' dataField="1"' : "";
      if (!role || !f) return `<pivotField${data} showAll="0"/>`;
      const items = f.items.map((v) => `<item x="${f.sharedIndex.get(keyOf(v)) ?? 0}"/>`).join("");
      return `<pivotField axis="${role}"${data} showAll="0"><items count="${f.items.length + 1}">${items}<item t="default"/></items></pivotField>`;
    })
    .join("");
  const multipleValues = dataFields.length > 1;
  const colFieldsXml =
    colField !== undefined
      ? `<colFields count="1"><field x="${colField}"/></colFields>`
      : multipleValues
        ? '<colFields count="1"><field x="-2"/></colFields>'
        : "";
  const colItems =
    colField !== undefined
      ? [...colKeys.map((_, k) => (k > 0 ? `<i><x v="${k}"/></i>` : "<i><x/></i>")), '<i t="grand"><x/></i>']
      : multipleValues
        ? dataFields.map((_, k) => (k > 0 ? `<i i="${k}"><x v="${k}"/></i>` : "<i><x/></i>"))
        : ["<i/>"];
  const subtotal = (fn: PivotFunction) => (fn === "sum" ? "" : ` subtotal="${fn}"`);
  const dataFieldsXml = dataFields
    .map(
      (d) =>
        `<dataField name="${esc(d.name)}" fld="${d.fld}"${subtotal(d.fn)} baseField="0" baseItem="0"${d.format ? ` numFmtId="${PIVOT_NUMBER_FORMATS[d.format]}"` : ""}/>`,
    )
    .join("");
  const pageFieldsXml = pageFields.length
    ? `<pageFields count="${pageFields.length}">${pageFields.map((j) => `<pageField fld="${j}" hier="-1"/>`).join("")}</pageFields>`
    : "";
  const firstHeaderRow = 1;
  const firstDataRow = colField !== undefined || multipleValues ? 2 : 1;
  const tableXml = [
    XML,
    `<pivotTableDefinition xmlns="${MAIN}" name="${esc(name)}" cacheId="{cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">`,
    `<location ref="${location}" firstHeaderRow="${firstHeaderRow}" firstDataRow="${firstDataRow}" firstDataCol="1"${pageFields.length ? ` rowPageCount="${pageFields.length}" colPageCount="1"` : ""}/>`,
    `<pivotFields count="${header.length}">${pivotFields}</pivotFields>`,
    `<rowFields count="${rowFields.length}">${rowFields.map((j) => `<field x="${j}"/>`).join("")}</rowFields>`,
    `<rowItems count="${rowItems.length}">${rowItems.join("")}</rowItems>`,
    colFieldsXml,
    `<colItems count="${colItems.length}">${colItems.join("")}</colItems>`,
    pageFieldsXml,
    `<dataFields count="${dataFields.length}">${dataFieldsXml}</dataFields>`,
    `<pivotTableStyleInfo name="${esc(options.style ?? "PivotStyleLight16")}" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>`,
    "</pivotTableDefinition>",
  ].join("");

  return {
    name,
    cells,
    top,
    left: at.column,
    headerRows: headerRows.map((r) => r + offset),
    boldRows: boldRows.map((r) => r + offset),
    totalRow: totalRow + offset,
    indents: new Map([...indents].map(([r, d]) => [r + offset, d])),
    valueFormats: [
      undefined,
      ...Array.from({ length: Math.max(...cells.map((r) => r.length)) - 1 }, (_, j) =>
        colField !== undefined ? dataFields[0]?.format : dataFields[j]?.format,
      ),
    ],
    location,
    tableXml,
    cacheXml,
    recordsXml,
  };
}
