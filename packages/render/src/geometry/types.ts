/** A preset shape as stored in gen/presets.ts: guide formulas and paths, values as guide names or literals. */
export interface PresetDefinition {
  /** Adjust values with their defaults, e.g. ["adj", "val 16667"]. */
  av?: [string, string][];
  /** Guides in evaluation order, e.g. ["x1", "+- hc dx 0"]. */
  gd?: [string, string][];
  /** Connection sites: [angle, x, y]. */
  cxn?: [string, string, string][];
  /** Text rectangle: [l, t, r, b]. Default: the whole shape. */
  rect?: [string, string, string, string];
  path: PresetPath[];
}

export type FillMode = "norm" | "none" | "lighten" | "lightenLess" | "darken" | "darkenLess";

export interface PresetPath {
  /** The path's own coordinate space; scaled to the shape. Default: the shape size. */
  w?: number;
  h?: number;
  fill?: Exclude<FillMode, "norm">;
  stroke?: false;
  cmds: PresetCommand[];
}

export type PresetCommand =
  | ["M", string, string]
  | ["L", string, string]
  | ["A", string, string, string, string]
  | ["Q", string, string, string, string]
  | ["C", string, string, string, string, string, string]
  | ["Z"];

/** A resolved path command in px, relative to the shape's top-left corner. */
export type PathCommand =
  | { op: "M" | "L"; x: number; y: number }
  | { op: "Q"; cx: number; cy: number; x: number; y: number }
  | { op: "C"; c1x: number; c1y: number; c2x: number; c2y: number; x: number; y: number }
  | {
      op: "A";
      /** Ellipse centre and radii. */
      cx: number;
      cy: number;
      rx: number;
      ry: number;
      /** Parametric start and end angles in radians. */
      start: number;
      end: number;
      counterClockwise: boolean;
    }
  | { op: "Z" };

export interface ShapePath {
  commands: PathCommand[];
  fill: FillMode;
  stroke: boolean;
}

export interface ConnectionSite {
  x: number;
  y: number;
  /** Direction a connector leaves the site, in degrees (0 = right, 90 = down). */
  angle: number;
}

/** A shape's outline in px, relative to its frame's top-left corner, before rotation and flips. */
export interface ShapeGeometry {
  paths: ShapePath[];
  /** Where text goes, relative to the frame. */
  textRect: { x: number; y: number; w: number; h: number };
  connectionSites: ConnectionSite[];
}
