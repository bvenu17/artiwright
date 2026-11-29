import { describe, expect, it } from "vitest";
import { parseCsv } from "./csv";
import { formatCell, formatClock, isNumeric, relativeTime } from "./format";
import { agentName, fileKind, toolLabel, transferLabel } from "./labels";

describe("formatClock", () => {
  it("shows m:ss, and h:mm:ss past an hour", () => {
    expect(formatClock(0)).toBe("0:00");
    expect(formatClock(42.9)).toBe("0:42");
    expect(formatClock(78)).toBe("1:18");
    expect(formatClock(3725)).toBe("1:02:05");
    expect(formatClock(-3)).toBe("0:00");
  });
});

describe("relativeTime", () => {
  const now = new Date(2026, 9, 18, 15, 0, 0).getTime() / 1000;
  it("reads naturally", () => {
    expect(relativeTime(now - 20, now)).toBe("just now");
    expect(relativeTime(now - 5 * 60, now)).toBe("5m ago");
    expect(relativeTime(now - 3 * 3600, now)).toBe("3h ago");
    expect(relativeTime(now - 24 * 3600, now)).toBe("Yesterday");
    expect(relativeTime(new Date(2026, 9, 14, 9).getTime() / 1000, now)).toBe("Wed");
    expect(relativeTime(new Date(2026, 2, 3).getTime() / 1000, now)).toBe("Mar 3");
    expect(relativeTime(new Date(2025, 2, 3).getTime() / 1000, now)).toBe("Mar 3, 2025");
  });
});

describe("table cells", () => {
  it("recognizes numbers", () => {
    for (const n of ["7452100", "$12.0M", "62%", "-3.5", "1,078,500", "(120)"])
      expect(isNumeric(n)).toBe(true);
    for (const t of ["Enterprise", "2026-11-30", "Q3 2026", "ACC-1001", ""]) expect(isNumeric(t)).toBe(false);
  });
  it("adds separators to long integers only", () => {
    expect(formatCell("7452100")).toBe("7,452,100");
    expect(formatCell("2026")).toBe("2026");
    expect(formatCell("12345.5")).toBe("12,345.5");
    expect(formatCell("Q3 2026")).toBe("Q3 2026");
  });
});

describe("parseCsv", () => {
  it("handles quotes, escaped quotes, CRLF and newlines in fields", () => {
    expect(parseCsv('a,b\r\n"x, y","say ""hi"""\n"two\nlines",3\n')).toEqual([
      ["a", "b"],
      ["x, y", 'say "hi"'],
      ["two\nlines", "3"],
    ]);
  });
  it("stops at maxRows", () => {
    expect(parseCsv("h\n1\n2\n3\n", 2)).toEqual([["h"], ["1"]]);
  });
});

describe("labels", () => {
  it("names agents, hand-offs and tools in plain language", () => {
    expect(agentName("brief_writer")).toBe("Brief writer");
    expect(agentName("some_new_agent")).toBe("Some new agent");
    expect(transferLabel("analyst")).toBe("Handed to the analyst");
    expect(transferLabel("report_builder")).toBe("Handed to the report builder");
    expect(toolLabel("artiwright_render").label).toBe("Looking at the slides");
    expect(toolLabel("artiwright_shapes")).toEqual({ label: "Shapes", icon: "tool" });
    expect(fileKind("a.PPTX")).toBe("deck");
    expect(fileKind("a.xlsx")).toBe("workbook");
  });
});
