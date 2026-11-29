import type { pb } from "@artiwright/model";
import { type ColorContext, css, resolveColor } from "./color.js";
import type { PathCommand } from "./geometry/types.js";
import type { RenderContext } from "./host.js";
import { px } from "./units.js";

export interface Stroke {
  color: string;
  width: number;
  cap: "butt" | "round" | "square";
  join: "round" | "bevel" | "miter";
  dash: number[];
  head: pb.LineEnd | undefined;
  tail: pb.LineEnd | undefined;
}

// Dash patterns in multiples of the line width (ST_PresetLineDashVal).
const DASHES: Record<string, number[]> = {
  solid: [],
  dot: [1, 1],
  sysDot: [1, 1],
  dash: [4, 3],
  sysDash: [3, 1],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  sysDashDot: [3, 1, 1, 1],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

export function strokeStyle(line: pb.Line | undefined, colors: ColorContext): Stroke | undefined {
  if (!line || line.fill?.kind.case !== "solid") return undefined;
  const color = resolveColor(line.fill.kind.value.color, colors);
  if (!color) return undefined;
  // An unset width is 0.75 pt (1 px), PowerPoint's default line.
  const width = line.width === undefined ? 1 : Math.max(px(line.width), 0.5);
  return {
    color: css(color),
    width,
    cap: line.cap === "rnd" ? "round" : line.cap === "sq" ? "square" : "butt",
    join: line.join === "bevel" ? "bevel" : line.join === "miter" ? "miter" : "round",
    dash: (DASHES[line.dash] ?? []).map((d) => d * width),
    head: hasEnd(line.head) ? line.head : undefined,
    tail: hasEnd(line.tail) ? line.tail : undefined,
  };
}

const hasEnd = (end: pb.LineEnd | undefined) => !!end?.type && end.type !== "none";

// Arrowhead size as a multiple of the line width (sm, med, lg).
const SIZE: Record<string, number> = { sm: 2, med: 3, lg: 5 };

interface End {
  x: number;
  y: number;
  /** Direction the arrow points (away from the line), in radians. */
  angle: number;
}

/** Where an open path starts and ends, and which way each end points. */
function ends(commands: readonly PathCommand[]): { head: End; tail: End } | undefined {
  const first = commands[0];
  const second = commands[1];
  const last = commands[commands.length - 1];
  if (first?.op !== "M" || !second || !last || last.op === "Z") return undefined;
  const lastPoint = endPoint(last);
  const before = commands.length >= 2 ? commands[commands.length - 2] : undefined;
  const beforePoint = before ? endPoint(before) : undefined;
  if (!lastPoint || !beforePoint) return undefined;
  const headTowards = firstControl(second) ?? { x: first.x, y: first.y };
  const tailFrom = lastControl(last) ?? beforePoint;
  return {
    head: { x: first.x, y: first.y, angle: Math.atan2(first.y - headTowards.y, first.x - headTowards.x) },
    tail: { ...lastPoint, angle: Math.atan2(lastPoint.y - tailFrom.y, lastPoint.x - tailFrom.x) },
  };
}

function endPoint(c: PathCommand): { x: number; y: number } | undefined {
  if (c.op === "Z") return undefined;
  if (c.op === "A") return { x: c.cx + c.rx * Math.cos(c.end), y: c.cy + c.ry * Math.sin(c.end) };
  return { x: c.x, y: c.y };
}

/** The point the path heads towards when it leaves its start. */
function firstControl(c: PathCommand): { x: number; y: number } | undefined {
  switch (c.op) {
    case "L":
      return { x: c.x, y: c.y };
    case "Q":
      return { x: c.cx, y: c.cy };
    case "C":
      return { x: c.c1x, y: c.c1y };
    default:
      return undefined;
  }
}

/** The point the path arrives from at its end (for curves, the last control point). */
function lastControl(c: PathCommand): { x: number; y: number } | undefined {
  switch (c.op) {
    case "Q":
      return { x: c.cx, y: c.cy };
    case "C":
      return { x: c.c2x, y: c.c2y };
    case "A": {
      // Tangent of the ellipse at the end angle, pointing along the sweep.
      const dir = c.counterClockwise ? -1 : 1;
      const x = c.cx + c.rx * Math.cos(c.end);
      const y = c.cy + c.ry * Math.sin(c.end);
      return { x: x + dir * c.rx * Math.sin(c.end), y: y - dir * c.ry * Math.cos(c.end) };
    }
    default:
      return undefined;
  }
}

/** How far to pull a line end back so the line stops inside the arrowhead instead of poking through. */
function inset(end: pb.LineEnd, width: number): number {
  const length = (SIZE[end.length] ?? 3) * width;
  switch (end.type) {
    case "triangle":
      return length * 0.9;
    case "stealth":
      return length * 0.6;
    case "arrow":
      return width / 2;
    default:
      return 0;
  }
}

/**
 * Shortens straight end segments of an open path to make room for arrowheads, and returns the
 * arrowheads to draw after stroking.
 */
export function withLineEnds(
  commands: readonly PathCommand[],
  stroke: Stroke,
): { commands: PathCommand[]; heads: Array<{ end: pb.LineEnd; at: End }> } {
  const found = stroke.head || stroke.tail ? ends(commands) : undefined;
  if (!found) return { commands: [...commands], heads: [] };
  const out = [...commands];
  const heads: Array<{ end: pb.LineEnd; at: End }> = [];
  if (stroke.head) {
    heads.push({ end: stroke.head, at: found.head });
    const first = out[0];
    const next = out[1];
    const d = inset(stroke.head, stroke.width);
    if (first?.op === "M" && next?.op === "L" && d > 0) {
      out[0] = {
        op: "M",
        x: first.x - Math.cos(found.head.angle) * d,
        y: first.y - Math.sin(found.head.angle) * d,
      };
    }
  }
  if (stroke.tail) {
    heads.push({ end: stroke.tail, at: found.tail });
    const last = out[out.length - 1];
    const d = inset(stroke.tail, stroke.width);
    if (last?.op === "L" && d > 0) {
      out[out.length - 1] = {
        op: "L",
        x: last.x - Math.cos(found.tail.angle) * d,
        y: last.y - Math.sin(found.tail.angle) * d,
      };
    }
  }
  return { commands: out, heads };
}

/** Draws one arrowhead with its tip at `at`, pointing along `at.angle`. */
export function drawLineEnd(ctx: RenderContext, end: pb.LineEnd, at: End, stroke: Stroke): void {
  const w = (SIZE[end.width] ?? 3) * stroke.width;
  const l = (SIZE[end.length] ?? 3) * stroke.width;
  ctx.save();
  ctx.translate(at.x, at.y);
  ctx.rotate(at.angle);
  ctx.setLineDash([]);
  ctx.fillStyle = stroke.color;
  ctx.strokeStyle = stroke.color;
  ctx.lineWidth = stroke.width;
  ctx.beginPath();
  switch (end.type) {
    case "triangle":
      ctx.moveTo(0, 0);
      ctx.lineTo(-l, -w / 2);
      ctx.lineTo(-l, w / 2);
      ctx.closePath();
      ctx.fill();
      break;
    case "stealth":
      ctx.moveTo(0, 0);
      ctx.lineTo(-l, -w / 2);
      ctx.lineTo(-l * 0.6, 0);
      ctx.lineTo(-l, w / 2);
      ctx.closePath();
      ctx.fill();
      break;
    case "diamond":
      ctx.moveTo(l / 2, 0);
      ctx.lineTo(0, -w / 2);
      ctx.lineTo(-l / 2, 0);
      ctx.lineTo(0, w / 2);
      ctx.closePath();
      ctx.fill();
      break;
    case "oval":
      ctx.ellipse(0, 0, l / 2, w / 2, 0, 0, Math.PI * 2);
      ctx.fill();
      break;
    case "arrow":
      ctx.lineCap = "round";
      ctx.lineJoin = "round";
      ctx.moveTo(-l, -w / 2);
      ctx.lineTo(0, 0);
      ctx.lineTo(-l, w / 2);
      ctx.stroke();
      break;
  }
  ctx.restore();
}
