import { describe, expect, it } from "vitest";
import { markNumericColumns } from "./markdown";

const text = (value: string) => ({ type: "text", value });
const cell = (tagName: string, value: string) => ({
  type: "element",
  tagName,
  properties: {},
  children: [text(value)],
});
const row = (tag: string, values: string[]) => ({
  type: "element",
  tagName: "tr",
  children: values.map((v) => cell(tag, v)),
});

describe("markNumericColumns", () => {
  it("right-aligns numeric columns, header included, and adds separators", () => {
    const table = {
      type: "element",
      tagName: "table",
      children: [
        { type: "element", tagName: "thead", children: [row("th", ["segment", "revenue_usd", "year"])] },
        {
          type: "element",
          tagName: "tbody",
          children: [
            row("td", ["Enterprise", "7452100", "2026"]),
            row("td", ["Mid-market", "3501500", "2025"]),
          ],
        },
      ],
    };
    markNumericColumns(table);
    const [head] = table.children[0].children;
    const [first] = table.children[1].children;
    expect(head.children.map((c) => c.properties)).toEqual([
      {},
      { className: ["num"] },
      { className: ["num"] },
    ]);
    expect(first.children.map((c) => c.children[0].value)).toEqual(["Enterprise", "7,452,100", "2026"]);
  });
});
