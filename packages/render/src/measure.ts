import { DEFAULT_THEME_FONTS, type pb } from "@artiwright/model";
import { colorContext } from "./color.js";
import { type RenderContext, createSurface } from "./host.js";
import { insets, layoutText } from "./text/layout.js";

let shared: RenderContext | undefined;

/** Deck-wide inputs text measurement needs: master text styles and theme fonts. */
export interface MeasureContext {
  presentation?: pb.Presentation | undefined;
}

/**
 * Size of a text body laid out at most `maxWidth` px wide (Infinity: one line per paragraph), with
 * the same engine and fonts the renderer draws with. Includes the body's insets.
 */
export function measureText(
  body: pb.TextBody,
  maxWidth: number,
  context: MeasureContext = {},
): { width: number; height: number } {
  shared ??= createSurface(1, 1).ctx;
  const ins = insets(body.body);
  const wide = Number.isFinite(maxWidth) ? maxWidth : 1e6;
  const p = context.presentation;
  const layout = layoutText(
    shared,
    // Measurement ignores anchoring and autofit: it asks how much room the text wants.
    {
      ...body,
      body: body.body ? ({ ...body.body, autoFit: 0, anchor: 0 } as pb.BodyProps) : undefined,
    } as pb.TextBody,
    { x: 0, y: 0, w: wide, h: 1e6 },
    {
      sources: {
        family: "other",
        master: p?.master?.textStyles,
        listStyles: [body.listStyle],
        colors: colorContext(p?.theme),
      },
      theme: {
        major: p?.theme?.fonts?.majorLatin || DEFAULT_THEME_FONTS.heading,
        minor: p?.theme?.fonts?.minorLatin || DEFAULT_THEME_FONTS.body,
      },
      slideNumber: 1,
    },
  );
  // Line boxes start at their margin; alignment only moves fragments, so this is the natural width.
  const content = Math.max(
    0,
    ...layout.lines.map((l) => l.x - layout.content.x + l.width),
    ...layout.bullets.map((b) => b.x - layout.content.x),
  );
  return { width: content + ins.l + ins.r, height: layout.height + ins.t + ins.b };
}
