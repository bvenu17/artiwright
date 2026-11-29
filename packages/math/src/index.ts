import {
  type Frame,
  type HelpEntry,
  type Shape,
  type Slide,
  optionSchemas,
  registerHelp,
} from "@artiwright/presentation";
import { TokenError, checkOptions, oneOf, strict, z } from "@artiwright/tokens";
import temml from "temml";
import { mathmlToOmml, mathmlToText } from "./omml.js";

export { mathmlToOmml, mathmlToText, parseXml } from "./omml.js";

export interface MathOptions {
  /** Where the equation goes, px. */
  frame: Frame;
  /** Text size, px (default 28). */
  fontSize?: number;
  /** Horizontal alignment (default "center"). */
  align?: "left" | "center" | "right";
  /** Text color (default "tx1"). */
  color?: string;
  /** The source is MathML rather than LaTeX. */
  mathml?: boolean;
  /** Shape name (default "equation"). */
  name?: string;
}

export const mathOptions = strict(
  {
    frame: optionSchemas.frame,
    fontSize: z.number().min(8).max(96).optional(),
    align: oneOf(["left", "center", "right"]).optional(),
    color: z.string().optional(),
    mathml: z.boolean().optional(),
    name: z.string().optional(),
  },
  { size: "fontSize", textSize: "fontSize", rect: "frame", position: "frame" },
);

/** LaTeX to MathML (temml), with a clear error for TeX it cannot read. */
export function latexToMathml(latex: string): string {
  try {
    return temml.renderToString(latex, { xml: true, throwOnError: true, displayMode: true });
  } catch (e) {
    throw new TokenError(
      `math: cannot read the LaTeX "${latex}": ${(e as Error).message.replace(/^Temml parse error:\\s*/i, "")}`,
      latex,
    );
  }
}

/**
 * An equation as a native Office equation (editable in PowerPoint's equation editor), from LaTeX
 * (or MathML), in one text box: `math(slide, "x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}", { frame })`.
 * Readers without equation support show its plain-text form.
 */
export function math(slide: Slide, source: string, options: MathOptions): Shape {
  checkOptions("math", mathOptions, options);
  if (typeof source !== "string" || !source.trim())
    throw new TokenError("math: pass the equation as a LaTeX string.", "source");
  const mathml = options.mathml ? source : latexToMathml(source);
  const omml = mathmlToOmml(mathml);
  return slide.shapes.add({
    geometry: "textbox",
    name: options.name ?? "equation",
    frame: options.frame,
    text: [{ text: mathmlToText(mathml), math: omml, align: options.align ?? "center" }],
    // Cambria Math is Office's equation font (drawn with metric-compatible Caladea in previews).
    textStyle: { size: options.fontSize ?? 28, color: options.color ?? "tx1", font: "Cambria Math" },
    textBox: { valign: "middle", autofit: "none", wrap: false },
  } as never);
}

/** help("math") answers from the same catalog as the rest. */
export const MATH_HELP: HelpEntry[] = [
  {
    path: "math",
    kind: "method",
    summary: "An equation from LaTeX as a native, editable Office equation in one text box.",
    doc:
      "An equation from LaTeX (or MathML with mathml: true) as a native Office equation, editable in PowerPoint's equation editor, in one text box. " +
      "Covers fractions, roots, sub- and superscripts, sums, products and integrals with limits, brackets, matrices (pmatrix, bmatrix), accents (hat, bar, vec) and text. " +
      "Readers without equation support show its plain-text form. Escape backslashes in JS strings, or use String.raw`…`.",
    signature: "math(slide, source: string, options: MathOptions): Shape",
    options: ["MathOptions"],
    examples: [
      "math(slide, String.raw`\\bar{x} = \\frac{1}{n}\\sum_{i=1}^{n} x_i`, { frame: { x: 240, y: 240, w: 800, h: 160 } })",
    ],
  },
  {
    path: "MathOptions",
    kind: "type",
    summary: "",
    fields: [
      { name: "frame", type: "Frame", doc: "Where the equation goes, px." },
      { name: "fontSize", type: "number", optional: true, doc: "Text size, px (default 28)." },
      {
        name: "align",
        type: '"left" | "center" | "right"',
        optional: true,
        doc: 'Horizontal alignment (default "center").',
        values: ["left", "center", "right"],
      },
      { name: "color", type: "string", optional: true, doc: 'Text color (default "tx1").' },
      { name: "mathml", type: "boolean", optional: true, doc: "The source is MathML rather than LaTeX." },
      { name: "name", type: "string", optional: true, doc: 'Shape name (default "equation").' },
    ],
  },
];

registerHelp(MATH_HELP);
