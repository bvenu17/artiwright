import type { pb } from "@artiwright/model";
import { arg, builtInGuides, evaluateGuides, toRadians } from "./evaluate.js";
import { PRESETS } from "./gen/presets.js";
import type { ConnectionSite, PathCommand, PresetPath, ShapeGeometry, ShapePath } from "./types.js";

// ST_ShapeType lists upArrow, but presetShapeDefinitions.xml has no entry for it: it is downArrow
// turned upside down (same adjust values, same guides).
const MIRRORED: Readonly<Record<string, string>> = { upArrow: "downArrow" };

/** Names of every preset geometry the renderer knows (all 187 values of ST_ShapeType). */
export const PRESET_NAMES: readonly string[] = [...Object.keys(PRESETS), ...Object.keys(MIRRORED)].sort();

/**
 * Outline of a preset shape at `w`×`h` px, with adjust values (1/100000 units, as in the model)
 * overriding the defaults. Unknown presets draw as rectangles.
 */
export function presetGeometry(
  name: string,
  w: number,
  h: number,
  adjust: Readonly<Record<string, number>> = {},
): ShapeGeometry {
  const mirrored = MIRRORED[name];
  if (mirrored) return flipVertical(presetGeometry(mirrored, w, h, adjust), h);
  const def = PRESETS[name || "rect"] ?? PRESETS.rect;
  if (!def) throw new Error("preset data is missing rect");
  const guides = builtInGuides(w, h);
  evaluateGuides(def.av, guides);
  for (const [key, value] of Object.entries(adjust)) guides.set(key, value);
  evaluateGuides(def.gd, guides);

  const paths = def.path.map((p) => buildPath(p, guides, w, h));
  const [l, t, r, b] = (def.rect ?? ["l", "t", "r", "b"]).map((token) => arg(token, guides)) as [
    number,
    number,
    number,
    number,
  ];
  const connectionSites: ConnectionSite[] = (def.cxn ?? []).map(([angle, x, y]) => ({
    x: arg(x, guides),
    y: arg(y, guides),
    angle: arg(angle, guides) / 60_000,
  }));
  return { paths, textRect: { x: l, y: t, w: r - l, h: b - t }, connectionSites };
}

/** The same outline turned upside down within a frame of height h. */
function flipVertical(g: ShapeGeometry, h: number): ShapeGeometry {
  const y = (v: number) => h - v;
  const paths = g.paths.map((p) => ({
    ...p,
    commands: p.commands.map((c): PathCommand => {
      switch (c.op) {
        case "M":
        case "L":
          return { ...c, y: y(c.y) };
        case "Q":
          return { ...c, cy: y(c.cy), y: y(c.y) };
        case "C":
          return { ...c, c1y: y(c.c1y), c2y: y(c.c2y), y: y(c.y) };
        case "A":
          return { ...c, cy: y(c.cy), start: -c.start, end: -c.end, counterClockwise: !c.counterClockwise };
        case "Z":
          return c;
      }
    }),
  }));
  const r = g.textRect;
  return {
    paths,
    textRect: { ...r, y: h - (r.y + r.h) },
    connectionSites: g.connectionSites.map((s) => ({ x: s.x, y: y(s.y), angle: (360 - s.angle) % 360 })),
  };
}

function buildPath(p: PresetPath, guides: ReadonlyMap<string, number>, w: number, h: number): ShapePath {
  // A path with its own w/h is drawn in that space and stretched to the shape.
  const sx = p.w ? w / p.w : 1;
  const sy = p.h ? h / p.h : 1;
  const x = (token: string) => arg(token, guides) * sx;
  const y = (token: string) => arg(token, guides) * sy;
  const commands: PathCommand[] = [];
  let cur = { x: 0, y: 0 };
  let start = cur;
  for (const c of p.cmds) {
    switch (c[0]) {
      case "M":
        cur = start = { x: x(c[1]), y: y(c[2]) };
        commands.push({ op: "M", ...cur });
        break;
      case "L":
        cur = { x: x(c[1]), y: y(c[2]) };
        commands.push({ op: "L", ...cur });
        break;
      case "Q":
        commands.push({ op: "Q", cx: x(c[1]), cy: y(c[2]), x: x(c[3]), y: y(c[4]) });
        cur = { x: x(c[3]), y: y(c[4]) };
        break;
      case "C":
        commands.push({
          op: "C",
          c1x: x(c[1]),
          c1y: y(c[2]),
          c2x: x(c[3]),
          c2y: y(c[4]),
          x: x(c[5]),
          y: y(c[6]),
        });
        cur = { x: x(c[5]), y: y(c[6]) };
        break;
      case "A": {
        const arc = arcFrom(
          cur,
          arg(c[1], guides),
          arg(c[2], guides),
          arg(c[3], guides),
          arg(c[4], guides),
          sx,
          sy,
        );
        commands.push(arc.command);
        cur = arc.end;
        break;
      }
      case "Z":
        commands.push({ op: "Z" });
        cur = start;
        break;
    }
  }
  return { commands, fill: p.fill ?? "norm", stroke: p.stroke !== false };
}

/**
 * An arcTo: the current point lies on an ellipse (radii rx, ry) at visual angle `stAng`, and the arc
 * sweeps `swAng` (both in 60,000ths of a degree; positive is clockwise on screen). Visual angles are
 * converted to the ellipse's parametric angles, as the preset guides (cat2/sat2) do.
 */
export function arcFrom(
  cur: { x: number; y: number },
  wR: number,
  hR: number,
  stAng: number,
  swAng: number,
  sx = 1,
  sy = 1,
): { command: PathCommand; end: { x: number; y: number } } {
  // Angles are visual angles in the path's own space. Parametric angles survive stretching the path
  // to the shape (visual ones do not), so convert with the unscaled radii, then scale.
  const t0 = parametric(toRadians(stAng), wR, hR);
  let sweep = parametric(toRadians(stAng + swAng), wR, hR) - t0;
  // Keep the sweep's direction and size: a full turn stays a full turn.
  if (Math.abs(swAng) >= 21_600_000) sweep = Math.sign(swAng) * 2 * Math.PI;
  else if (swAng > 0 && sweep <= 0) sweep += 2 * Math.PI;
  else if (swAng < 0 && sweep >= 0) sweep -= 2 * Math.PI;
  else if (swAng === 0) sweep = 0;
  const rx = wR * sx;
  const ry = hR * sy;
  const cx = cur.x - rx * Math.cos(t0);
  const cy = cur.y - ry * Math.sin(t0);
  const t1 = t0 + sweep;
  return {
    command: {
      op: "A",
      cx,
      cy,
      rx: Math.abs(rx),
      ry: Math.abs(ry),
      start: t0,
      end: t1,
      counterClockwise: sweep < 0,
    },
    end: { x: cx + rx * Math.cos(t1), y: cy + ry * Math.sin(t1) },
  };
}

function parametric(visual: number, rx: number, ry: number): number {
  return Math.atan2(rx * Math.sin(visual), ry * Math.cos(visual));
}

/** Outline of a custom geometry (model paths, EMU coordinates in each path's own space). */
export function customGeometry(custom: pb.CustomGeometry, w: number, h: number): ShapeGeometry {
  const paths = custom.paths.map((p): ShapePath => {
    const pw = Number(p.width);
    const ph = Number(p.height);
    const sx = pw > 0 ? w / pw : 1;
    const sy = ph > 0 ? h / ph : 1;
    const X = (v: bigint | undefined) => Number(v ?? 0n) * sx;
    const Y = (v: bigint | undefined) => Number(v ?? 0n) * sy;
    const commands: PathCommand[] = [];
    let cur = { x: 0, y: 0 };
    let start = cur;
    for (const { command: c } of p.commands) {
      switch (c.case) {
        case "moveTo":
          cur = start = { x: X(c.value.x), y: Y(c.value.y) };
          commands.push({ op: "M", ...cur });
          break;
        case "lineTo":
          cur = { x: X(c.value.x), y: Y(c.value.y) };
          commands.push({ op: "L", ...cur });
          break;
        case "quadTo":
          cur = { x: X(c.value.end?.x), y: Y(c.value.end?.y) };
          commands.push({ op: "Q", cx: X(c.value.control?.x), cy: Y(c.value.control?.y), ...cur });
          break;
        case "cubicTo":
          cur = { x: X(c.value.end?.x), y: Y(c.value.end?.y) };
          commands.push({
            op: "C",
            c1x: X(c.value.control1?.x),
            c1y: Y(c.value.control1?.y),
            c2x: X(c.value.control2?.x),
            c2y: Y(c.value.control2?.y),
            ...cur,
          });
          break;
        case "arcTo": {
          const arc = arcFrom(
            cur,
            Number(c.value.widthRadius),
            Number(c.value.heightRadius),
            c.value.startAngle,
            c.value.swingAngle,
            sx,
            sy,
          );
          commands.push(arc.command);
          cur = arc.end;
          break;
        }
        case "close":
          commands.push({ op: "Z" });
          cur = start;
          break;
      }
    }
    return { commands, fill: p.noFill ? "none" : "norm", stroke: !p.noStroke };
  });
  return { paths, textRect: { x: 0, y: 0, w, h }, connectionSites: [] };
}

/** Replays path commands on a Canvas2D context (after beginPath). */
export function tracePath(
  ctx: {
    moveTo(x: number, y: number): void;
    lineTo(x: number, y: number): void;
    quadraticCurveTo(cx: number, cy: number, x: number, y: number): void;
    bezierCurveTo(c1x: number, c1y: number, c2x: number, c2y: number, x: number, y: number): void;
    ellipse(
      x: number,
      y: number,
      rx: number,
      ry: number,
      rotation: number,
      start: number,
      end: number,
      ccw?: boolean,
    ): void;
    closePath(): void;
  },
  commands: readonly PathCommand[],
): void {
  for (const c of commands) {
    switch (c.op) {
      case "M":
        ctx.moveTo(c.x, c.y);
        break;
      case "L":
        ctx.lineTo(c.x, c.y);
        break;
      case "Q":
        ctx.quadraticCurveTo(c.cx, c.cy, c.x, c.y);
        break;
      case "C":
        ctx.bezierCurveTo(c.c1x, c.c1y, c.c2x, c.c2y, c.x, c.y);
        break;
      case "A":
        if (c.rx > 0 && c.ry > 0) ctx.ellipse(c.cx, c.cy, c.rx, c.ry, 0, c.start, c.end, c.counterClockwise);
        break;
      case "Z":
        ctx.closePath();
        break;
    }
  }
}
