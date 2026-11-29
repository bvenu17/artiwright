import { pb } from "@artiwright/model";
import {
  type Connector,
  type Frame,
  type Group,
  type Shape,
  Shape as ShapeClass,
  type Slide,
} from "@artiwright/presentation";
import { measureText } from "@artiwright/render";
import { create } from "@bufbuild/protobuf";

export interface MermaidOptions {
  /** Where the diagram goes, px. It is scaled down to fit (never up beyond 1.25×), and centered. */
  frame: Frame;
  /** Text size of node labels, px, before scaling (default 18). */
  fontSize?: number;
  /** Node fill (default "bg1"), outline (default "accent1") and text color (default "tx1"). */
  fill?: string;
  line?: string;
  color?: string;
  /** Connector routing between nodes (default "elbow"). */
  connectors?: "straight" | "elbow" | "curved";
  /** Group name (default "diagram"). */
  name?: string;
}

export interface MermaidResult {
  /** Every shape, connector and label, grouped so the diagram moves as one. */
  group: Group;
  /** Node shapes by mermaid id. */
  nodes: Record<string, Shape>;
  connectors: Connector[];
  /** Statements read but without effect (class, style, click, …). */
  ignored: string[];
}

/** The deck a slide belongs to, for measuring text with its theme fonts. */
export function presentationOf(slide: Slide): pb.Presentation | undefined {
  const deck = slide.owner?.toProto();
  return deck?.body.case === "presentation" ? deck.body.value : undefined;
}

/** Fits a drawing of the given bounds into a frame: scaled down to fit (at most 1.25× up), centered. */
export function fitTo(
  bounds: { minX: number; minY: number; maxX: number; maxY: number },
  frame: Frame,
  maxScale = 1.25,
) {
  const { x, y, w, h } = frame;
  const scale = Math.min(
    maxScale,
    w / Math.max(1, bounds.maxX - bounds.minX),
    h / Math.max(1, bounds.maxY - bounds.minY),
  );
  const ox = x + (w - (bounds.maxX - bounds.minX) * scale) / 2 - bounds.minX * scale;
  const oy = y + (h - (bounds.maxY - bounds.minY) * scale) / 2 - bounds.minY * scale;
  return {
    scale,
    x: (v: number) => Math.round(ox + v * scale),
    y: (v: number) => Math.round(oy + v * scale),
    box: (bx: number, by: number, bw: number, bh: number) => ({
      x: Math.round(ox + bx * scale),
      y: Math.round(oy + by * scale),
      w: Math.max(1, Math.round(bw * scale)),
      h: Math.max(1, Math.round(bh * scale)),
    }),
  };
}

/** Width and height of a label at a size, as the slide will draw it. */
export function measure(label: string, px: number, presentation: pb.Presentation | undefined) {
  const shape = new ShapeClass({
    geometry: "textbox",
    frame: { x: 0, y: 0, w: 1, h: 1 },
    text: label,
    textStyle: { size: px },
    textBox: { insets: 0, wrap: false },
  } as never);
  const proto = create(pb.ElementSchema, shape.toProto());
  const body = proto.kind.case === "shape" ? proto.kind.value.text : undefined;
  if (!body) return { width: px * label.length * 0.5, height: px * 1.2 };
  const m = measureText(body, 100_000, presentation ? { presentation } : {});
  return { width: m.width, height: m.height };
}

export type Side = "top" | "bottom" | "left" | "right";
export type Placed = { x: number; y: number; width: number; height: number };

/** The middle of a node's side, in layout coordinates. */
export function glue(n: Placed, side: Side): [number, number] {
  if (side === "left") return [n.x - n.width / 2, n.y];
  if (side === "right") return [n.x + n.width / 2, n.y];
  if (side === "top") return [n.x, n.y - n.height / 2];
  return [n.x, n.y + n.height / 2];
}

/** The sides a connector picks between two nodes when none are given: the facing ones. */
export function autoSides(a: Placed, b: Placed, along: boolean): readonly [Side, Side] {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  if (along ? Math.abs(dy) < Math.abs(dx) || dx === 0 : Math.abs(dx) > Math.abs(dy))
    return dx >= 0 ? ["right", "left"] : ["left", "right"];
  return dy >= 0 ? ["bottom", "top"] : ["top", "bottom"];
}
