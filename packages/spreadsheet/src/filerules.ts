import type { pb } from "@artiwright/model";
import { colorHex, formatOf } from "./imported.js";
import type { CompareOperator, ConditionalRuleInput, ScalePoint, ValidationInput } from "./rules.js";

const OPERATOR_BACK: Record<string, CompareOperator> = {
  greaterThan: ">",
  greaterThanOrEqual: ">=",
  lessThan: "<",
  lessThanOrEqual: "<=",
  equal: "=",
  notEqual: "!=",
  between: "between",
  notBetween: "notBetween",
};

const TYPES_BACK: Record<string, ConditionalRuleInput["type"]> = {
  containsBlanks: "blanks",
  notContainsBlanks: "noBlanks",
  containsErrors: "errors",
  notContainsErrors: "noErrors",
  duplicateValues: "duplicates",
  uniqueValues: "unique",
};

/** A value from a rule's formula: a number when it is one, else a formula ("=…"). */
function fileValue(formula: string | undefined): number | string {
  if (formula === undefined || formula === "") return 0;
  const n = Number(formula);
  if (Number.isFinite(n) && /^-?[\d.]+(e-?\d+)?$/i.test(formula.trim())) return n;
  if (/^".*"$/.test(formula)) return formula.slice(1, -1).replace(/""/g, '"');
  return `=${formula}`;
}

function pointOf(p: pb.ConditionalValue | undefined): ScalePoint | undefined {
  if (!p?.type) return undefined;
  const type = (p.type === "num" ? "number" : p.type) as ScalePoint["type"];
  const out: ScalePoint = { type };
  if (p.value !== "") out.value = fileValue(p.value);
  return out;
}

/**
 * A conditional format rule read from a file, as the input conditionalFormats.add() takes, or
 * undefined for a kind it can't express (the rule is then kept as it was, and can be removed).
 */
export function ruleFromFile(
  r: pb.ConditionalRule,
  theme: pb.Theme | undefined,
): ConditionalRuleInput | undefined {
  const format = formatOf(r.format, undefined, theme) ?? {};
  switch (r.type) {
    case "cellIs": {
      const operator = OPERATOR_BACK[r.operator];
      if (!operator) return undefined;
      const rule: ConditionalRuleInput = {
        type: "cellIs",
        operator,
        value: fileValue(r.formulas[0]),
        format,
      };
      if (r.formulas[1] !== undefined) rule.value2 = fileValue(r.formulas[1]);
      return rule;
    }
    case "expression":
      return { type: "expression", formula: `=${r.formulas[0] ?? ""}`, format };
    case "colorScale": {
      const colors = (r.colorScale?.colors ?? []).map((c) => colorHex(c, theme) ?? "#FFFFFF");
      if (colors.length !== 2 && colors.length !== 3) return undefined;
      const points = (r.colorScale?.points ?? []).map((p) => pointOf(p) ?? { type: "min" as const });
      return { type: "colorScale", colors: colors as [string, string], points };
    }
    case "dataBar": {
      const rule: ConditionalRuleInput = {
        type: "dataBar",
        color: colorHex(r.dataBar?.color, theme) ?? "#638EC6",
      };
      const min = pointOf(r.dataBar?.min);
      const max = pointOf(r.dataBar?.max);
      if (min) rule.min = min;
      if (max) rule.max = max;
      if (r.dataBar?.hideValue) rule.showValue = false;
      return rule;
    }
    case "iconSet": {
      const rule: ConditionalRuleInput = { type: "iconSet", icons: r.iconSet?.name || "3TrafficLights1" };
      const thresholds = (r.iconSet?.points ?? [])
        .slice(1)
        .map((p) => Number(p.value))
        .filter(Number.isFinite);
      if (thresholds.length) rule.thresholds = thresholds;
      if (r.iconSet?.reverse) rule.reverse = true;
      if (r.iconSet?.hideValue) rule.showValue = false;
      return rule;
    }
    case "top10":
      return { type: r.bottom ? "bottom" : "top", count: r.rank || 10, percent: r.percent, format };
    case "aboveAverage":
      return { type: r.belowAverage ? "belowAverage" : "aboveAverage", format };
    case "containsText":
    case "notContainsText":
    case "beginsWith":
    case "endsWith":
      return { type: r.type, text: r.text, format };
    case "timePeriod":
      return r.timePeriod
        ? ({ type: "datePeriod", period: r.timePeriod, format } as ConditionalRuleInput)
        : undefined;
    default: {
      const type = TYPES_BACK[r.type];
      return type ? ({ type, format } as ConditionalRuleInput) : undefined;
    }
  }
}

/** A validation rule read from a file, as validations.add() takes it, or undefined when it can't be expressed. */
export function validationFromFile(v: pb.DataValidation): ValidationInput | undefined {
  const type = (v.type || "any") as ValidationInput["type"] | "any";
  if (type === "any") return undefined;
  const out: ValidationInput = { type };
  if (type === "list") {
    if (/^".*"$/.test(v.formula1)) out.values = v.formula1.slice(1, -1).split(",");
    else out.source = v.formula1;
    if (v.hideDropdown) out.dropdown = false;
  } else if (type === "custom") {
    out.formula = `=${v.formula1}`;
  } else {
    const operator = OPERATOR_BACK[v.operator || "between"];
    if (!operator) return undefined;
    out.operator = operator;
    if (operator === "between" || operator === "notBetween") {
      out.min = fileValue(v.formula1);
      out.max = fileValue(v.formula2);
    } else {
      out.value = fileValue(v.formula1);
    }
  }
  if (!v.allowBlank) out.allowBlank = false;
  if (v.prompt) out.prompt = v.promptTitle ? { title: v.promptTitle, text: v.prompt } : v.prompt;
  if (v.error) {
    const style = v.errorStyle as "stop" | "warning" | "information" | "";
    out.error =
      v.errorTitle || style
        ? { text: v.error, ...(v.errorTitle ? { title: v.errorTitle } : {}), ...(style ? { style } : {}) }
        : v.error;
  }
  return out;
}
