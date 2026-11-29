import { pb } from "@artiwright/model";

/** A placeholder slot on a layout. Frames are fractions of the slide size, so layouts fit 16:9 and 4:3. */
export interface PlaceholderDef {
  /** Name used to fill it: slide.placeholders.get("title"). */
  name: string;
  type: pb.PlaceholderType;
  index: number;
  size?: pb.PlaceholderSize;
  vertical?: boolean;
  /** [x, y, w, h] as fractions of the slide. */
  box: [number, number, number, number];
  /** Prompt shown in PowerPoint's layout view. */
  prompt?: string;
  /** "text" placeholders take text; "content" take text, pictures or tables; "picture" takes pictures. */
  accepts: "text" | "content" | "picture";
  /** Vertical anchor of the text in the placeholder. */
  anchor?: "top" | "middle" | "bottom";
  /** Overrides of the master text style for this placeholder (PowerPoint's per-layout defaults). */
  style?: PlaceholderStyle;
}

export interface PlaceholderStyle {
  align?: "left" | "center" | "right";
  /** false removes the bullet and indent. */
  bullet?: false;
  bold?: boolean;
  /** px */
  size?: number;
  color?: string;
}

const pt = (points: number) => (points * 96) / 72;
// Darker than other muted text: footers sit on the slide background, which some themes tint.
const FOOTER_STYLE = { bullet: false, size: pt(12), color: "tx1+25" } as const;

export interface LayoutDef {
  /** Name used in slides.add({ layout }). */
  key: string;
  /** Name shown in PowerPoint's layout gallery. */
  name: string;
  /** ST_SlideLayoutType. */
  type: string;
  placeholders: PlaceholderDef[];
}

const T = pb.PlaceholderType;
const S = pb.PlaceholderSize;

const TITLE: PlaceholderDef = {
  name: "title",
  type: T.TITLE,
  index: 0,
  box: [0.06875, 0.0528, 0.8625, 0.1935],
  prompt: "Click to add title",
  accepts: "text",
  anchor: "middle",
};
const BODY: PlaceholderDef = {
  name: "body",
  type: T.OBJECT,
  index: 1,
  box: [0.06875, 0.2535, 0.8625, 0.6045],
  prompt: "Click to add text",
  accepts: "content",
};

/** Footer slots shared by every layout (and the master). */
export const FOOTERS: PlaceholderDef[] = [
  {
    name: "date",
    type: T.DATE,
    index: 10,
    size: S.HALF,
    box: [0.06875, 0.9268, 0.225, 0.0532],
    accepts: "text",
    style: { ...FOOTER_STYLE, align: "left" },
    anchor: "middle",
  },
  {
    name: "footer",
    type: T.FOOTER,
    index: 11,
    size: S.QUARTER,
    box: [0.3375, 0.9268, 0.325, 0.0532],
    accepts: "text",
    style: { ...FOOTER_STYLE, align: "center" },
    anchor: "middle",
  },
  {
    name: "slideNumber",
    type: T.SLIDE_NUMBER,
    index: 12,
    size: S.QUARTER,
    box: [0.70625, 0.9268, 0.225, 0.0532],
    accepts: "text",
    style: { ...FOOTER_STYLE, align: "right" },
    anchor: "middle",
  },
];

/** The eleven layouts PowerPoint ships in a blank presentation. */
export const STANDARD_LAYOUTS: LayoutDef[] = [
  {
    key: "title",
    name: "Title Slide",
    type: "title",
    placeholders: [
      {
        name: "title",
        type: T.CENTER_TITLE,
        index: 0,
        box: [0.125, 0.1637, 0.75, 0.3316],
        prompt: "Click to add title",
        accepts: "text",
        style: { align: "center" },
        anchor: "bottom",
      },
      {
        name: "subtitle",
        type: T.SUBTITLE,
        index: 1,
        box: [0.125, 0.5003, 0.75, 0.23],
        prompt: "Click to add subtitle",
        accepts: "text",
        style: { align: "center", bullet: false, size: pt(24) },
      },
    ],
  },
  { key: "title-and-content", name: "Title and Content", type: "obj", placeholders: [TITLE, BODY] },
  {
    key: "section",
    name: "Section Header",
    type: "secHead",
    placeholders: [
      {
        name: "title",
        type: T.TITLE,
        index: 0,
        box: [0.0698, 0.2665, 0.8625, 0.4449],
        prompt: "Click to add title",
        accepts: "text",
        anchor: "bottom",
      },
      {
        name: "body",
        type: T.BODY,
        index: 1,
        box: [0.0698, 0.7157, 0.8625, 0.234],
        prompt: "Click to add text",
        accepts: "text",
        style: { bullet: false, size: pt(24), color: "tx1+25" },
      },
    ],
  },
  {
    key: "two-content",
    name: "Two Content",
    type: "twoObj",
    placeholders: [
      TITLE,
      {
        name: "left",
        type: T.OBJECT,
        index: 1,
        size: S.HALF,
        box: [0.06875, 0.2535, 0.425, 0.6045],
        prompt: "Click to add text",
        accepts: "content",
      },
      {
        name: "right",
        type: T.OBJECT,
        index: 2,
        size: S.HALF,
        box: [0.50625, 0.2535, 0.425, 0.6045],
        prompt: "Click to add text",
        accepts: "content",
      },
    ],
  },
  {
    key: "comparison",
    name: "Comparison",
    type: "twoTxTwoObj",
    placeholders: [
      { ...TITLE, box: [0.0698, 0.0532, 0.8625, 0.1932] },
      {
        name: "leftHeading",
        type: T.BODY,
        index: 1,
        box: [0.0698, 0.2339, 0.423, 0.1192],
        prompt: "Click to add text",
        accepts: "text",
        style: { bullet: false, bold: true, size: pt(24) },
        anchor: "bottom",
      },
      {
        name: "left",
        type: T.OBJECT,
        index: 2,
        size: S.HALF,
        box: [0.0698, 0.3531, 0.423, 0.5331],
        prompt: "Click to add text",
        accepts: "content",
      },
      {
        name: "rightHeading",
        type: T.BODY,
        index: 3,
        size: S.QUARTER,
        box: [0.5061, 0.2339, 0.4251, 0.1192],
        prompt: "Click to add text",
        accepts: "text",
        style: { bullet: false, bold: true, size: pt(24) },
        anchor: "bottom",
      },
      {
        name: "right",
        type: T.OBJECT,
        index: 4,
        size: S.QUARTER,
        box: [0.5061, 0.3531, 0.4251, 0.5331],
        prompt: "Click to add text",
        accepts: "content",
      },
    ],
  },
  { key: "title-only", name: "Title Only", type: "titleOnly", placeholders: [TITLE] },
  { key: "blank", name: "Blank", type: "blank", placeholders: [] },
  {
    key: "content-with-caption",
    name: "Content with Caption",
    type: "objTx",
    placeholders: [
      {
        name: "title",
        type: T.TITLE,
        index: 0,
        box: [0.0698, 0.0667, 0.3223, 0.2333],
        prompt: "Click to add title",
        accepts: "text",
        style: { size: pt(32) },
        anchor: "bottom",
      },
      {
        name: "body",
        type: T.OBJECT,
        index: 1,
        box: [0.425, 0.144, 0.5061, 0.7106],
        prompt: "Click to add text",
        accepts: "content",
      },
      {
        name: "caption",
        type: T.BODY,
        index: 2,
        size: S.HALF,
        box: [0.0698, 0.3, 0.3223, 0.5557],
        prompt: "Click to add text",
        accepts: "text",
        style: { bullet: false, size: pt(16) },
      },
    ],
  },
  {
    key: "picture-with-caption",
    name: "Picture with Caption",
    type: "picTx",
    placeholders: [
      {
        name: "title",
        type: T.TITLE,
        index: 0,
        box: [0.0698, 0.0667, 0.3223, 0.2333],
        prompt: "Click to add title",
        accepts: "text",
        style: { size: pt(32) },
        anchor: "bottom",
      },
      {
        name: "picture",
        type: T.PICTURE,
        index: 1,
        box: [0.425, 0.144, 0.5061, 0.7106],
        prompt: "Click icon to add picture",
        accepts: "picture",
      },
      {
        name: "caption",
        type: T.BODY,
        index: 2,
        size: S.HALF,
        box: [0.0698, 0.3, 0.3223, 0.5557],
        prompt: "Click to add text",
        accepts: "text",
        style: { bullet: false, size: pt(16) },
      },
    ],
  },
  {
    key: "title-vertical-text",
    name: "Title and Vertical Text",
    type: "vertTx",
    placeholders: [TITLE, { ...BODY, type: T.BODY, vertical: true, accepts: "text" }],
  },
  {
    key: "vertical-title-text",
    name: "Vertical Title and Text",
    type: "vertTitleAndTx",
    placeholders: [
      { ...TITLE, vertical: true, box: [0.7156, 0.0532, 0.2156, 0.8461] },
      { ...BODY, type: T.BODY, vertical: true, box: [0.0688, 0.0532, 0.634, 0.8461], accepts: "text" },
    ],
  },
];

export const LAYOUT_KEYS = STANDARD_LAYOUTS.map((l) => l.key);

/** Resolves a fractional box to px for a slide size. */
export function frameFor(box: PlaceholderDef["box"], size: { width: number; height: number }) {
  const [x, y, w, h] = box;
  const r = (n: number) => Math.round(n * 100) / 100;
  return { x: r(x * size.width), y: r(y * size.height), w: r(w * size.width), h: r(h * size.height) };
}
