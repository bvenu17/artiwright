/**
 * A rehype plugin for the agents' Markdown tables: columns whose cells are all numbers get the class
 * "num" (right-aligned, tabular figures), and long integers get thousands separators.
 */

import { formatCell, isNumeric } from "./format";

interface HNode {
  type: string;
  tagName?: string;
  value?: string;
  properties?: Record<string, unknown>;
  children?: HNode[];
}

const elements = (node: HNode, tag?: string): HNode[] =>
  (node.children ?? []).filter((c) => c.type === "element" && (!tag || c.tagName === tag));

function textOf(node: HNode): string {
  if (node.type === "text") return node.value ?? "";
  return (node.children ?? []).map(textOf).join("");
}

function rows(table: HNode, section: "thead" | "tbody"): HNode[][] {
  return elements(table, section).flatMap((s) => elements(s, "tr").map((tr) => elements(tr)));
}

function addClass(cell: HNode, name: string): void {
  cell.properties ??= {};
  const props = cell.properties;
  const current = props.className;
  const list = Array.isArray(current) ? current.map(String) : typeof current === "string" ? [current] : [];
  if (!list.includes(name)) props.className = [...list, name];
}

export function markNumericColumns(table: HNode): void {
  const body = rows(table, "tbody");
  const head = rows(table, "thead");
  const width = Math.max(0, ...[...head, ...body].map((r) => r.length));
  for (let col = 0; col < width; col++) {
    const values = body.map((r) => (r[col] ? textOf(r[col]).trim() : "")).filter(Boolean);
    if (!values.length || !values.every(isNumeric)) continue;
    for (const row of [...head, ...body]) {
      const cell = row[col];
      if (!cell) continue;
      addClass(cell, "num");
      const only = cell.children?.length === 1 ? cell.children[0] : undefined;
      if (cell.tagName === "td" && only?.type === "text" && only.value) only.value = formatCell(only.value);
    }
  }
}

function walk(node: HNode): void {
  if (node.type === "element" && node.tagName === "table") markNumericColumns(node);
  node.children?.forEach(walk);
}

export function rehypeNumericColumns() {
  return (tree: unknown) => walk(tree as HNode);
}
