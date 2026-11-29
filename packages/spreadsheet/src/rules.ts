/**
 * Conditional formats and data validation on a sheet: the rule types, the `sheet.conditionalFormats`
 * and `sheet.validations` collections, and the rules' file form (rules read from a file are written
 * back as they were unless changed).
 */
import { dateToSerial, renameSheet } from "@artiwright/formula";
import type { pb } from "@artiwright/model";
import { colorFrom } from "@artiwright/presentation";
import { TokenError, checkOptions } from "@artiwright/tokens";
import type { DescMessage, MessageInitShape } from "@bufbuild/protobuf";
import { ruleFromFile, validationFromFile } from "./filerules.js";
import { area } from "./range.js";
import * as schemas from "./schemas.js";
import type { Worksheet } from "./sheet.js";
import { type CellFormatInput, toCellStyle } from "./style.js";

type Init<T extends DescMessage> = MessageInitShape<T>;

export type CompareOperator = ">" | ">=" | "<" | "<=" | "=" | "!=" | "between" | "notBetween";

export interface ScalePoint {
  type: "min" | "max" | "number" | "percent" | "percentile" | "formula";
  value?: number | string;
}

export type ConditionalRuleInput =
  | {
      type: "cellIs";
      operator: CompareOperator;
      value: number | string | Date;
      value2?: number | string | Date;
      format: CellFormatInput;
    }
  | { type: "expression"; formula: string; format: CellFormatInput }
  | { type: "colorScale"; colors: [string, string] | [string, string, string]; points?: ScalePoint[] }
  | { type: "dataBar"; color?: string; min?: ScalePoint; max?: ScalePoint; showValue?: boolean }
  | { type: "iconSet"; icons?: string; thresholds?: number[]; reverse?: boolean; showValue?: boolean }
  | { type: "top" | "bottom"; count?: number; percent?: boolean; format: CellFormatInput }
  | { type: "aboveAverage" | "belowAverage"; format: CellFormatInput }
  | {
      type: "containsText" | "notContainsText" | "beginsWith" | "endsWith";
      text: string;
      format: CellFormatInput;
    }
  | { type: "blanks" | "noBlanks" | "errors" | "noErrors" | "duplicates" | "unique"; format: CellFormatInput }
  | {
      type: "datePeriod";
      period:
        | "today"
        | "yesterday"
        | "tomorrow"
        | "last7Days"
        | "thisWeek"
        | "lastWeek"
        | "nextWeek"
        | "thisMonth"
        | "lastMonth"
        | "nextMonth";
      format: CellFormatInput;
    };

export interface ValidationInput {
  type: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
  /** list: the allowed items. */
  values?: Array<string | number>;
  /** list: cells holding the items, e.g. "Lists!$A$2:$A$6". */
  source?: string;
  /** Number, date, time and length rules (default "between" when min and max are given). */
  operator?: CompareOperator;
  min?: number | Date | string;
  max?: number | Date | string;
  value?: number | Date | string;
  /** custom: a formula true for allowed values, e.g. "=ISNUMBER(B2)". */
  formula?: string;
  allowBlank?: boolean;
  /** list: show the in-cell dropdown (default true). */
  dropdown?: boolean;
  prompt?: string | { title?: string; text: string };
  error?: string | { title?: string; text: string; style?: "stop" | "warning" | "information" };
}

/** A rule as a sheet snapshot holds it; `file` locates one read from the file. */
export interface RuleJSON {
  ranges: string[];
  rule: unknown;
  file?: number[];
}

const OPERATORS: Record<string, string> = {
  ">": "greaterThan",
  ">=": "greaterThanOrEqual",
  "<": "lessThan",
  "<=": "lessThanOrEqual",
  "=": "equal",
  "==": "equal",
  "!=": "notEqual",
  "<>": "notEqual",
  between: "between",
  notBetween: "notBetween",
};

/** A conditional format or validation rule; `file` links one read from the file to its original. */
interface RuleEntry<I, P> {
  ranges: string[];
  rule?: I;
  file?: {
    group: number;
    index: number;
    proto: P;
    whole?: pb.DataValidation;
    ranges: string[];
    input: I | undefined;
  };
}

/** The `sheet.conditionalFormats` collection. */
export type FormatCollection = ReturnType<SheetRules["formatCollection"]>;
/** The `sheet.validations` collection. */
export type ValidationCollection = ReturnType<SheetRules["validationCollection"]>;

/** @internal A sheet's conditional formats and validation rules, the file's own included. */
export class SheetRules {
  private readonly rules: RuleEntry<ConditionalRuleInput, pb.ConditionalRule>[] = [];
  private readonly checks: RuleEntry<ValidationInput, pb.DataValidation>[] = [];

  constructor(private readonly sheet: Worksheet) {}

  formatCollection() {
    const rules: SheetRules = this;
    const sheet = this.sheet;
    return {
      /**
       * Formats cells by rule: `add("C2:C13", { type: "cellIs", operator: "<", value: 0, format: { color: "red-700" } })`,
       * `add("D2:D13", { type: "dataBar", color: "accent1" })`, `add("B2:B13", { type: "colorScale", colors: ["white", "green-400"] })`.
       */
      add: (ranges: string | string[], rule: ConditionalRuleInput): Worksheet => {
        checkOptions("conditionalFormats.add", schemas.conditionalRule, rule);
        const list = typeof ranges === "string" ? ranges.split(/[\s,]+/).filter(Boolean) : ranges;
        for (const r of list) area(r, "conditionalFormats.add");
        this.rules.push({ ranges: list, rule });
        sheet.changed();
        return sheet;
      },
      /** How many conditional format rules the sheet has. */
      count: (): number => this.rules.length,
      /**
       * The rules, in order (later ones apply first in Excel), including those read from the file.
       * A file rule Artiwright can't express has no `rule`; it is kept and can be removed.
       */
      get items(): ReadonlyArray<{
        ranges: string[];
        rule?: ConditionalRuleInput;
        fromFile: boolean;
        kind: string;
      }> {
        return rules.rules.map((r) => ({
          ranges: [...r.ranges],
          ...(r.rule ? { rule: r.rule } : {}),
          fromFile: r.file !== undefined,
          kind: r.rule?.type ?? r.file?.proto.type ?? "",
        }));
      },
      /** Replaces a rule (by its position in items) and keeps its ranges unless new ones are given. */
      replace: (index: number, rule: ConditionalRuleInput, ranges?: string | string[]): Worksheet => {
        checkOptions("conditionalFormats.replace", schemas.conditionalRule, rule);
        const entry = entryAt(this.rules, index, "conditionalFormats.replace");
        entry.rule = rule;
        if (ranges !== undefined)
          entry.ranges = typeof ranges === "string" ? ranges.split(/[\s,]+/).filter(Boolean) : ranges;
        sheet.changed();
        return sheet;
      },
      /** Removes a rule by its position in items. */
      remove: (index: number): Worksheet => {
        entryAt(this.rules, index, "conditionalFormats.remove");
        this.rules.splice(index, 1);
        sheet.changed();
        return sheet;
      },
      /** Removes every rule, or those touching a range: `clear("C2:C40")`. */
      clear: (range?: string): Worksheet => {
        removeTouching(this.rules, range, "conditionalFormats.clear");
        sheet.changed();
        return sheet;
      },
    };
  }

  validationCollection() {
    const rules: SheetRules = this;
    const sheet = this.sheet;
    return {
      /**
       * Limits what can be typed in cells: `add("E2:E20", { type: "list", values: ["Low", "High"] })`,
       * `add("B2:B20", { type: "decimal", min: 0, max: 1, error: "Use a rate from 0 to 1." })`.
       */
      add: (ranges: string | string[], rule: ValidationInput): Worksheet => {
        checkOptions("validations.add", schemas.validation, rule);
        const list = typeof ranges === "string" ? ranges.split(/[\s,]+/).filter(Boolean) : ranges;
        for (const r of list) area(r, "validations.add");
        validationFormulas(rule);
        this.checks.push({ ranges: list, rule });
        return sheet;
      },
      /** How many validation rules the sheet has. */
      count: (): number => this.checks.length,
      /** The rules, including those read from the file (a file rule Artiwright can't express has no `rule`). */
      get items(): ReadonlyArray<{
        ranges: string[];
        rule?: ValidationInput;
        fromFile: boolean;
        kind: string;
      }> {
        return rules.checks.map((c) => ({
          ranges: [...c.ranges],
          ...(c.rule ? { rule: c.rule } : {}),
          fromFile: c.file !== undefined,
          kind: c.rule?.type ?? c.file?.proto.type ?? "",
        }));
      },
      /** Replaces a rule (by its position in items) and keeps its ranges unless new ones are given. */
      replace: (index: number, rule: ValidationInput, ranges?: string | string[]): Worksheet => {
        checkOptions("validations.replace", schemas.validation, rule);
        validationFormulas(rule);
        const entry = entryAt(this.checks, index, "validations.replace");
        entry.rule = rule;
        if (ranges !== undefined)
          entry.ranges = typeof ranges === "string" ? ranges.split(/[\s,]+/).filter(Boolean) : ranges;
        return sheet;
      },
      /** Removes a rule by its position in items. */
      remove: (index: number): Worksheet => {
        entryAt(this.checks, index, "validations.remove");
        this.checks.splice(index, 1);
        return sheet;
      },
      /** Removes every rule, or those touching a range. */
      clear: (range?: string): Worksheet => {
        removeTouching(this.checks, range, "validations.clear");
        return sheet;
      },
    };
  }

  /** Conditional format rules in the order they were added. */
  ruleList(): ReadonlyArray<{ ranges: string[]; rule: ConditionalRuleInput }> {
    return this.rules.filter(
      (r): r is { ranges: string[]; rule: ConditionalRuleInput } => r.rule !== undefined,
    );
  }

  /** Points rule formulas and list sources that use sheet `from` at `to`. */
  renameRefs(from: string, to: string): void {
    const re = (f: string) => renameSheet(f, from, to);
    const text = <T>(v: T): T => (typeof v === "string" && v.startsWith("=") ? (re(v) as T) : v);
    for (const r of this.rules) {
      if (!r.rule) continue;
      const rule = r.rule as Record<string, unknown>;
      for (const k of ["formula", "value", "value2"])
        if (k in rule) rule[k] = k === "formula" ? re(String(rule[k])) : text(rule[k]);
    }
    for (const c of this.checks) {
      if (!c.rule) continue;
      const rule = c.rule as unknown as Record<string, unknown>;
      if (typeof rule.source === "string") rule.source = renameSheet(`=${rule.source}`, from, to).slice(1);
      for (const k of ["formula", "min", "max", "value"]) if (k in rule) rule[k] = text(rule[k]);
    }
  }

  clear(): void {
    this.rules.length = 0;
    this.checks.length = 0;
  }

  /** The file's conditional formats and validation, as rule entries that remember where they came from. */
  importFrom(proto: pb.Worksheet, theme: pb.Theme | undefined): void {
    proto.conditionalFormats.forEach((g, group) => {
      g.rules.forEach((rule, index) => {
        const input = ruleFromFile(rule, theme);
        this.rules.push({
          ranges: [...g.ranges],
          ...(input ? { rule: input } : {}),
          file: { group, index, proto: rule, ranges: [...g.ranges], input },
        });
      });
    });
    proto.validations.forEach((v, group) => {
      const input = validationFromFile(v);
      this.checks.push({
        ranges: [...v.ranges],
        ...(input ? { rule: input } : {}),
        file: { group, index: 0, proto: v, whole: v, ranges: [...v.ranges], input },
      });
    });
  }

  toJSON(): { rules: RuleJSON[]; checks: RuleJSON[] } {
    return {
      rules: this.rules.map((r) => ({
        ranges: r.ranges,
        rule: r.rule,
        ...(r.file ? { file: [r.file.group, r.file.index] } : {}),
      })),
      checks: this.checks.map((c) => ({
        ranges: c.ranges,
        rule: c.rule,
        ...(c.file ? { file: [c.file.group, 0] } : {}),
      })),
    };
  }

  /** Restores rules from a snapshot, relinking those read from the file's `proto`. */
  restore(
    json: { rules: readonly RuleJSON[]; checks: readonly RuleJSON[] },
    proto: pb.Worksheet | undefined,
    theme: pb.Theme | undefined,
  ): void {
    for (const r of json.rules) {
      const entry: RuleEntry<ConditionalRuleInput, pb.ConditionalRule> = { ranges: r.ranges };
      if (r.rule) entry.rule = reviveDates(r.rule) as ConditionalRuleInput;
      const [group, index] = r.file ?? [];
      const g = group === undefined ? undefined : proto?.conditionalFormats[group];
      const original = index === undefined ? undefined : g?.rules[index];
      if (g && original && group !== undefined && index !== undefined)
        entry.file = {
          group,
          index,
          proto: original,
          ranges: [...g.ranges],
          input: ruleFromFile(original, theme),
        };
      this.rules.push(entry);
    }
    for (const c of json.checks) {
      const entry: RuleEntry<ValidationInput, pb.DataValidation> = { ranges: c.ranges };
      if (c.rule) entry.rule = reviveDates(c.rule) as ValidationInput;
      const group = c.file?.[0];
      const original = group === undefined ? undefined : proto?.validations[group];
      if (original && group !== undefined)
        entry.file = {
          group,
          index: 0,
          proto: original,
          whole: original,
          ranges: [...original.ranges],
          input: validationFromFile(original),
        };
      this.checks.push(entry);
    }
  }

  /** Conditional formats: a group from the file (`groups`) that is whole and unchanged is written as it was. */
  formatsProto(groups: readonly pb.ConditionalFormat[]): Init<typeof pb.ConditionalFormatSchema>[] {
    const intact = groups.map((g, gi) => {
      const members = this.rules.filter((r) => r.file?.group === gi);
      return members.length === g.rules.length && members.every(unchanged);
    });
    const out: Init<typeof pb.ConditionalFormatSchema>[] = [];
    const emitted = new Set<number>();
    for (const r of this.rules) {
      const f = r.file;
      if (f && intact[f.group]) {
        if (!emitted.has(f.group)) out.push(groups[f.group] as pb.ConditionalFormat);
        emitted.add(f.group);
      } else if (f && unchanged(r)) {
        out.push({ ranges: r.ranges, rules: [f.proto] });
      } else if (r.rule) {
        out.push({ ranges: r.ranges, rules: [ruleProto(r.rule, r.ranges)] });
      }
    }
    return out;
  }

  validationsProto(): Init<typeof pb.DataValidationSchema>[] {
    return this.checks.map((c) =>
      c.file?.whole && unchanged(c) ? c.file.whole : validationProto(c.ranges, c.rule as ValidationInput),
    );
  }
}

/** Dates in rules come back from JSON as ISO strings; make them Dates again. */
function reviveDates(v: unknown): unknown {
  if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/.test(v)) return new Date(v);
  if (Array.isArray(v)) return v.map(reviveDates);
  if (v && typeof v === "object")
    return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, reviveDates(x)]));
  return v;
}

/** A rule from the file that nobody changed: written back exactly as it was. */
function unchanged(r: RuleEntry<unknown, unknown>): boolean {
  const f = r.file;
  return (
    f !== undefined &&
    JSON.stringify(r.rule ?? null) === JSON.stringify(f.input ?? null) &&
    r.ranges.join(" ") === f.ranges.join(" ")
  );
}

function entryAt<T>(list: T[], index: number, where: string): T {
  const entry = list[index];
  if (entry === undefined)
    throw new TokenError(
      `${where}: no rule ${index}; the sheet has ${list.length} (0 to ${list.length - 1}).`,
      String(index),
    );
  return entry;
}

/** Removes the rules that touch a range (all of them without one). */
function removeTouching(list: Array<{ ranges: string[] }>, range: string | undefined, where: string): void {
  if (range === undefined) {
    list.length = 0;
    return;
  }
  const a = area(range, where);
  for (let i = list.length - 1; i >= 0; i--) {
    const touches = (list[i] as { ranges: string[] }).ranges.some((r) => {
      const b = area(r, where);
      return b.top <= a.bottom && a.top <= b.bottom && b.left <= a.right && a.left <= b.right;
    });
    if (touches) list.splice(i, 1);
  }
}

function literal(v: number | string | Date, where: string): string {
  if (typeof v === "number") return String(v);
  if (v instanceof Date) return String(dateToSerial(v));
  if (v.startsWith("=")) return v.slice(1);
  if (v === "") throw new TokenError(`${where}: the value is empty.`, v);
  return `"${v.replace(/"/g, '""')}"`;
}

function point(
  p: ScalePoint | undefined,
  fallback: ScalePoint["type"],
): Init<typeof pb.ConditionalValueSchema> {
  const type = p?.type ?? fallback;
  const out: Init<typeof pb.ConditionalValueSchema> = { type: type === "number" ? "num" : type };
  if (p?.value !== undefined) out.value = String(p.value).replace(/^=/, "");
  return out;
}

function ruleProto(rule: ConditionalRuleInput, ranges: string[]): Init<typeof pb.ConditionalRuleSchema> {
  const look = "format" in rule ? toCellStyle(rule.format) : undefined;
  const withLook = (r: Init<typeof pb.ConditionalRuleSchema>): Init<typeof pb.ConditionalRuleSchema> => {
    if (look) r.format = look;
    return r;
  };
  switch (rule.type) {
    case "cellIs": {
      const formulas = [literal(rule.value, "conditionalFormats.add")];
      if (rule.operator === "between" || rule.operator === "notBetween") {
        if (rule.value2 === undefined)
          throw new TokenError(`conditionalFormats.add: "${rule.operator}" needs value2.`, "value2");
        formulas.push(literal(rule.value2, "conditionalFormats.add"));
      }
      return withLook({ type: "cellIs", operator: OPERATORS[rule.operator] ?? rule.operator, formulas });
    }
    case "expression":
      return withLook({ type: "expression", formulas: [rule.formula.replace(/^=/, "")] });
    case "colorScale": {
      const points =
        rule.points ??
        (rule.colors.length === 3
          ? [{ type: "min" as const }, { type: "percentile" as const, value: 50 }, { type: "max" as const }]
          : [{ type: "min" as const }, { type: "max" as const }]);
      if (points.length !== rule.colors.length)
        throw new TokenError("conditionalFormats.add: give one point per color.", "points");
      return {
        type: "colorScale",
        colorScale: { points: points.map((p) => point(p, "min")), colors: rule.colors.map(colorFrom) },
      };
    }
    case "dataBar":
      return {
        type: "dataBar",
        dataBar: {
          min: point(rule.min, "min"),
          max: point(rule.max, "max"),
          color: colorFrom(rule.color ?? "accent1"),
          hideValue: rule.showValue === false,
        },
      };
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: {
          name: rule.icons ?? "3TrafficLights1",
          points: (rule.thresholds ?? []).map((t) => ({ type: "percent", value: String(t) })),
          reverse: rule.reverse ?? false,
          hideValue: rule.showValue === false,
        },
      };
    case "top":
    case "bottom":
      return withLook({
        type: "top10",
        rank: rule.count ?? 10,
        percent: rule.percent ?? false,
        bottom: rule.type === "bottom",
      });
    case "aboveAverage":
    case "belowAverage":
      return withLook({ type: "aboveAverage", belowAverage: rule.type === "belowAverage" });
    case "containsText":
    case "notContainsText":
    case "beginsWith":
    case "endsWith":
      return withLook({ type: rule.type, text: rule.text });
    case "datePeriod":
      return withLook({ type: "timePeriod", timePeriod: rule.period });
    default: {
      const map = {
        blanks: "containsBlanks",
        noBlanks: "notContainsBlanks",
        errors: "containsErrors",
        noErrors: "notContainsErrors",
        duplicates: "duplicateValues",
        unique: "uniqueValues",
      } as const;
      void ranges;
      return withLook({ type: map[rule.type] });
    }
  }
}

function validationFormulas(v: ValidationInput): [string, string?] {
  const where = "validations.add";
  if (v.type === "list") {
    if (v.source) return [v.source.replace(/^=/, "")];
    if (!v.values?.length) throw new TokenError(`${where}: a list needs values or a source range.`, "values");
    const items = v.values.map(String);
    if (items.some((i) => i.includes(",")))
      throw new TokenError(
        `${where}: list items can't contain commas; put them in cells and use source.`,
        "values",
      );
    const text = `"${items.join(",")}"`;
    if (text.length > 257)
      throw new TokenError(
        `${where}: a typed list is limited to 255 characters; put the items in cells and use source.`,
        "values",
      );
    return [text];
  }
  if (v.type === "custom") {
    if (!v.formula) throw new TokenError(`${where}: a custom rule needs a formula.`, "formula");
    return [v.formula.replace(/^=/, "")];
  }
  const op =
    v.operator ??
    (v.min !== undefined && v.max !== undefined
      ? "between"
      : v.min !== undefined
        ? ">="
        : v.max !== undefined
          ? "<="
          : undefined);
  if (!op) throw new TokenError(`${where}: give min and/or max (or operator and value).`, v.type);
  const two = op === "between" || op === "notBetween";
  const first = two ? v.min : (v.value ?? (op.startsWith(">") ? v.min : v.max));
  if (first === undefined || (two && v.max === undefined))
    throw new TokenError(`${where}: "${op}" needs ${two ? "min and max" : "a value"}.`, op);
  const f = (x: number | Date | string) =>
    x instanceof Date ? String(dateToSerial(x)) : String(x).replace(/^=/, "");
  return two ? [f(first), f(v.max as number)] : [f(first)];
}

function validationProto(ranges: string[], v: ValidationInput): Init<typeof pb.DataValidationSchema> {
  const [formula1, formula2] = validationFormulas(v);
  const op =
    v.operator ??
    (v.min !== undefined && v.max !== undefined
      ? "between"
      : v.min !== undefined
        ? ">="
        : v.max !== undefined
          ? "<="
          : undefined);
  const out: Init<typeof pb.DataValidationSchema> = {
    ranges,
    type: v.type,
    formula1,
    allowBlank: v.allowBlank ?? true,
  };
  if (formula2 !== undefined) out.formula2 = formula2;
  if (op && v.type !== "list" && v.type !== "custom") out.operator = OPERATORS[op] ?? op;
  if (v.type === "list" && v.dropdown === false) out.hideDropdown = true;
  if (v.prompt) {
    const p = typeof v.prompt === "string" ? { text: v.prompt } : v.prompt;
    out.prompt = p.text;
    if (p.title) out.promptTitle = p.title;
  }
  if (v.error) {
    const e = typeof v.error === "string" ? { text: v.error } : v.error;
    out.error = e.text;
    if (e.title) out.errorTitle = e.title;
    if ("style" in e && e.style) out.errorStyle = e.style;
  }
  return out;
}
