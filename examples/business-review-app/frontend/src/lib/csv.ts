/** A small RFC 4180 CSV parser: quoted fields, escaped quotes ("") and newlines inside quotes. */
export function parseCsv(text: string, maxRows = Number.POSITIVE_INFINITY): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (c === '"') {
        quoted = false;
      } else {
        field += c;
      }
    } else if (c === '"') {
      quoted = true;
    } else if (c === ",") {
      row.push(field);
      field = "";
    } else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(field);
      rows.push(row);
      if (rows.length >= maxRows) return rows;
      row = [];
      field = "";
    } else {
      field += c;
    }
  }
  if (field || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export interface TableColumn {
  /** Unique within the table: the column's name, with "~2", "~3"… on repeated names. */
  key: string;
  name: string;
  index: number;
}

export interface TableRow {
  /** The row's line number among the data rows (1-based). Rows of a file never reorder. */
  line: number;
  cells: string[];
}

/** A header row and data rows, with stable React keys for both. */
export function toTable([header = [], ...rows]: string[][]): { columns: TableColumn[]; rows: TableRow[] } {
  const seen = new Map<string, number>();
  const columns = header.map((name, index) => {
    const count = (seen.get(name) ?? 0) + 1;
    seen.set(name, count);
    return { key: count === 1 ? name : `${name}~${count}`, name, index };
  });
  return { columns, rows: rows.map((cells, i) => ({ line: i + 1, cells })) };
}
