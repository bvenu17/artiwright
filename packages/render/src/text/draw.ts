import { css } from "../color.js";
import type { RenderContext } from "../host.js";
import { emulation, fontMetrics } from "./fonts.js";
import { type TextLayout, fontString, measure } from "./layout.js";
import type { RunStyle } from "./style.js";

const PT = 96 / 72;

/** Draws laid-out text. Coordinates are the shape's local px (the layout's own space). */
export function drawText(ctx: RenderContext, layout: TextLayout): void {
  ctx.save();
  if (layout.vertical) rotateForVertical(ctx, layout);
  ctx.textBaseline = "alphabetic";
  ctx.textAlign = "left";
  for (const b of layout.bullets) {
    ctx.font = fontString(b.style, b.family, b.sizePx);
    ctx.letterSpacing = "0px";
    ctx.fillStyle = css(b.style.color);
    ctx.fillText(b.text, b.x, b.baseline);
  }
  for (const line of layout.lines) {
    if (line.math) {
      line.math.draw(ctx, line.x, line.baseline);
      continue;
    }
    for (const f of line.fragments) {
      if (!f.text || (/^\s+$/.test(f.text) && !f.style.underline && !f.style.highlight)) continue;
      const full = f.style.size * PT * layout.fontScale;
      const shift = f.style.baseline * full;
      const y = line.baseline - shift;
      const m = fontMetrics(f.family, f.style.bold, f.style.italic);
      if (f.style.highlight) {
        ctx.fillStyle = css(f.style.highlight);
        ctx.fillRect(f.x, y - m.ascent * f.sizePx, f.width, (m.ascent + m.descent) * f.sizePx);
      }
      if (!/^\s+$/.test(f.text)) {
        ctx.font = fontString(f.style, f.family, f.sizePx);
        ctx.letterSpacing = `${f.style.spacing * PT}px`;
        ctx.fillStyle = css(f.style.color);
        if (emulation(f.family, f.style.bold, f.style.italic)) {
          // The stand-in is squeezed or stretched to the requested font's width.
          const natural = ctx.measureText(f.text).width;
          const target = measure(ctx, f.text, f.style, f.family, f.sizePx);
          ctx.font = fontString(f.style, f.family, f.sizePx);
          ctx.save();
          ctx.translate(f.x, y);
          if (natural > 0) ctx.scale(target / natural, 1);
          ctx.fillText(f.text, 0, 0);
          ctx.restore();
        } else ctx.fillText(f.text, f.x, y);
      }
      decorate(ctx, f.style, f.x, f.width, y, f.sizePx);
    }
  }
  ctx.restore();
}

/** Underline and strikethrough. */
function decorate(
  ctx: RenderContext,
  style: RunStyle,
  x: number,
  width: number,
  baseline: number,
  size: number,
): void {
  const underline = style.underline && style.underline !== "none" ? style.underline : "";
  const strike = style.strike && style.strike !== "noStrike" ? style.strike : "";
  if (!underline && !strike) return;
  const thickness = Math.max(
    1,
    size * (underline.startsWith("heavy") || underline.endsWith("Heavy") ? 0.1 : 0.055),
  );
  ctx.strokeStyle = css(style.color);
  ctx.lineWidth = thickness;
  const line = (y: number, dash: number[] = []) => {
    ctx.setLineDash(dash);
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + width, y);
    ctx.stroke();
  };
  if (underline) {
    const y = baseline + size * 0.1;
    const dash = underline.startsWith("dot")
      ? [thickness, thickness * 1.5]
      : underline.startsWith("dash")
        ? [thickness * 4, thickness * 2]
        : [];
    line(y, dash);
    if (underline === "dbl") line(y + thickness * 2);
  }
  if (strike) {
    const y = baseline - size * 0.28;
    line(strike === "dblStrike" ? y - thickness : y);
    if (strike === "dblStrike") line(y + thickness);
  }
  ctx.setLineDash([]);
}

/** Rotated text: the layout was made in a box turned by 90°; map it back onto the frame. */
function rotateForVertical(ctx: RenderContext, layout: TextLayout): void {
  const c = layout.content;
  // The content box (w = frame text height) sits at c.x, c.y; its unrotated extent is c.h × c.w.
  if (layout.vertical === "vert270") {
    ctx.translate(c.x, c.y + c.w);
    ctx.rotate(-Math.PI / 2);
  } else {
    ctx.translate(c.x + c.h, c.y);
    ctx.rotate(Math.PI / 2);
  }
  ctx.translate(-c.x, -c.y);
}
