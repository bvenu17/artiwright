import { anchorFor, emuToPx, newCreationId, type pb, pxToEmu } from "@artiwright/model";
import { presetGeometry } from "@artiwright/render";
import { TokenError } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import type { SlideElement } from "./collections.js";
import { type ArrowType, type LineOptions, line as lineInit } from "./convert.js";
import type { Frame } from "./shape.js";

export type Side = "top" | "right" | "bottom" | "left";

export interface ConnectOptions {
  /** straight (default), elbow (right angles) or curved. */
  kind?: "straight" | "elbow" | "curved";
  /** Stroke string or options. Default "1.5px solid slate-500". */
  line?: string | LineOptions;
  /** Arrowhead at the target end. Default "triangle"; false for none. */
  arrow?: ArrowType | false;
  /** Sides to connect; chosen from the shapes' positions when omitted. */
  fromSide?: Side;
  toSide?: Side;
  name?: string;
}

/** Something a connector can attach to: its frame and (optional) preset geometry. */
export interface Connectable {
  readonly creationId: string;
  toProto(): MessageInitShape<typeof pb.ElementSchema>;
}

// Connection site indices per preset (ECMA-376 presetShapeDefinitions cxnLst order).
const RECT_SITES: Record<Side, number> = { top: 0, left: 1, bottom: 2, right: 3 };
const ELLIPSE_SITES: Record<Side, number> = { top: 0, left: 2, bottom: 4, right: 6 };
const SITES: Record<string, Record<Side, number>> = {
  rect: RECT_SITES,
  roundRect: RECT_SITES,
  diamond: RECT_SITES,
  flowChartProcess: RECT_SITES,
  flowChartDecision: RECT_SITES,
  flowChartAlternateProcess: RECT_SITES,
  flowChartTerminator: RECT_SITES,
  ellipse: ELLIPSE_SITES,
  flowChartConnector: ELLIPSE_SITES,
};

const PRESET = {
  straight: "straightConnector1",
  elbow: "bentConnector3",
  curved: "curvedConnector3",
} as const;

/** Frame in px of an element, from its model form. */
export function frameOf(element: Connectable, fallback?: Frame): Frame {
  const f = element.toProto().frame;
  if (f) {
    return {
      x: emuToPx(Number(f.x)),
      y: emuToPx(Number(f.y)),
      w: emuToPx(Number(f.width)),
      h: emuToPx(Number(f.height)),
    };
  }
  if (fallback) return fallback;
  throw new TokenError("This element has no frame to connect to.", "connect");
}

/**
 * The connection site on a side of any preset shape, from its ECMA-376 definition: the site
 * furthest out on that side, nearest the middle of it (a cylinder's right side, a hexagon's point).
 */
function siteFor(preset: string, side: Side): number | undefined {
  let sites: Array<{ x: number; y: number }>;
  try {
    sites = presetGeometry(preset, 1000, 1000).connectionSites;
  } catch {
    return undefined;
  }
  if (!sites.length) return undefined;
  const score = (p: { x: number; y: number }) =>
    side === "left"
      ? -p.x * 4 - Math.abs(p.y - 500)
      : side === "right"
        ? p.x * 4 - Math.abs(p.y - 500)
        : side === "top"
          ? -p.y * 4 - Math.abs(p.x - 500)
          : p.y * 4 - Math.abs(p.x - 500);
  let best = 0;
  sites.forEach((p, i) => {
    if (score(p) > score(sites[best] as { x: number; y: number })) best = i;
  });
  return best;
}

function presetOf(element: Connectable): string | undefined {
  const kind = element.toProto().kind;
  if (kind?.case === "shape") {
    const s = kind.value;
    if (s.custom) return undefined;
    return s.preset || "rect";
  }
  if (kind?.case === "picture") return kind.value.preset || "rect";
  return undefined;
}

function point(frame: Frame, side: Side): { x: number; y: number } {
  switch (side) {
    case "top":
      return { x: frame.x + frame.w / 2, y: frame.y };
    case "bottom":
      return { x: frame.x + frame.w / 2, y: frame.y + frame.h };
    case "left":
      return { x: frame.x, y: frame.y + frame.h / 2 };
    case "right":
      return { x: frame.x + frame.w, y: frame.y + frame.h / 2 };
  }
}

/** Picks facing sides: horizontal when the shapes are further apart sideways than vertically. */
export function chooseSides(a: Frame, b: Frame): [Side, Side] {
  const dx = b.x + b.w / 2 - (a.x + a.w / 2);
  const dy = b.y + b.h / 2 - (a.y + a.h / 2);
  if (Math.abs(dx) >= Math.abs(dy)) return dx >= 0 ? ["right", "left"] : ["left", "right"];
  return dy >= 0 ? ["bottom", "top"] : ["top", "bottom"];
}

export class Connector {
  readonly creationId = newCreationId();

  constructor(
    /** The elements it joins. */
    readonly from: Connectable & { frame?: Frame },
    /** The element the arrow points at. */
    readonly to: Connectable & { frame?: Frame },
    /** How it was drawn: kind, line, arrow and sides. */
    readonly options: ConnectOptions = {},
  ) {
    if (from === to) throw new TokenError("A connector needs two different elements.", "connect");
    // Build once now so mistakes surface here; toProto() rebuilds so the connector follows its ends.
    this.build();
  }

  /** Agent-facing anchor, e.g. `sh_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("sh", this.creationId);
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.build();
  }

  private build(): MessageInitShape<typeof pb.ElementSchema> {
    const { from, to, options } = this;
    const a = frameOf(from, from.frame);
    const b = frameOf(to, to.frame);
    const [autoFrom, autoTo] = chooseSides(a, b);
    const fromSide = options.fromSide ?? autoFrom;
    const toSide = options.toSide ?? autoTo;
    const s = point(a, fromSide);
    const e = point(b, toSide);
    const kind = options.kind ?? "straight";
    if (!(kind in PRESET))
      throw new TokenError(`Unknown connector kind "${kind}". Use straight, elbow or curved.`, kind);

    const line = lineInit(options.line ?? "1.5px solid slate-500");
    const arrow = options.arrow ?? "triangle";
    if (arrow !== false && arrow !== "none" && !line.tail)
      line.tail = { type: arrow, width: "med", length: "med" };

    // Geometry. Elbow and curved presets run horizontal-vertical-horizontal; for vertical routes
    // the box is rotated 90° (flips apply before rotation, so they are chosen in local space).
    const vertical = kind !== "straight" && (fromSide === "top" || fromSide === "bottom");
    let frame: Frame;
    let transform: MessageInitShape<typeof pb.TransformSchema> | undefined;
    if (vertical) {
      const w = Math.abs(e.y - s.y);
      const h = Math.abs(e.x - s.x);
      const cx = (s.x + e.x) / 2;
      const cy = (s.y + e.y) / 2;
      frame = { x: cx - w / 2, y: cy - h / 2, w, h };
      transform = { rotation: 90 * 60_000, flipH: s.y > e.y, flipV: s.x < e.x };
    } else {
      frame = {
        x: Math.min(s.x, e.x),
        y: Math.min(s.y, e.y),
        w: Math.abs(e.x - s.x),
        h: Math.abs(e.y - s.y),
      };
      if (e.x < s.x || e.y < s.y) transform = { rotation: 0, flipH: e.x < s.x, flipV: e.y < s.y };
    }

    const end = (target: Connectable, visible: Side) => {
      const preset = presetOf(target);
      // Sites are defined on the unflipped shape: a mirrored shape's left site shows on its right.
      const t = target.toProto().transform;
      const side: Side =
        t?.flipH && (visible === "left" || visible === "right")
          ? visible === "left"
            ? "right"
            : "left"
          : t?.flipV && (visible === "top" || visible === "bottom")
            ? visible === "top"
              ? "bottom"
              : "top"
            : visible;
      const site = preset === undefined ? undefined : (SITES[preset]?.[side] ?? siteFor(preset, side));
      return site === undefined ? undefined : { elementId: target.creationId, site };
    };
    const connector: MessageInitShape<typeof pb.ConnectorSchema> = { preset: PRESET[kind], line };
    const start = end(from, fromSide);
    const finish = end(to, toSide);
    if (start) connector.start = start;
    if (finish) connector.end = finish;

    const element: MessageInitShape<typeof pb.ElementSchema> = {
      creationId: this.creationId,
      name: options.name ?? "",
      frame: {
        x: BigInt(pxToEmu(frame.x)),
        y: BigInt(pxToEmu(frame.y)),
        width: BigInt(pxToEmu(frame.w)),
        height: BigInt(pxToEmu(frame.h)),
      },
      kind: { case: "connector", value: connector },
    };
    if (transform) element.transform = transform;
    return element;
  }
}

export class Group {
  readonly creationId = newCreationId();

  constructor(
    /** The members, back to front. */
    readonly children: SlideElement[],
    /** Role name for the group. */
    readonly name = "",
  ) {
    if (children.length < 2) throw new TokenError("A group needs at least two elements.", "group");
  }

  /** Agent-facing anchor, e.g. `sh_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("sh", this.creationId);
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    const protos = this.children.map((c) => c.toProto());
    const boxes = protos.map((p) => {
      const f = p.frame;
      if (!f) throw new TokenError("Placeholders that inherit their position cannot be grouped.", "group");
      const x = f.x ?? 0n;
      const y = f.y ?? 0n;
      return { x, y, right: x + (f.width ?? 0n), bottom: y + (f.height ?? 0n) };
    });
    const min = (a: bigint, b: bigint) => (a < b ? a : b);
    const max = (a: bigint, b: bigint) => (a > b ? a : b);
    const x = boxes.map((b) => b.x).reduce(min);
    const y = boxes.map((b) => b.y).reduce(min);
    const right = boxes.map((b) => b.right).reduce(max);
    const bottom = boxes.map((b) => b.bottom).reduce(max);
    return {
      creationId: this.creationId,
      name: this.name,
      frame: { x, y, width: right - x, height: bottom - y },
      kind: { case: "group", value: { children: protos } },
    };
  }
}
