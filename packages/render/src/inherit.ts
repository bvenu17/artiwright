import { pb } from "@artiwright/model";

/**
 * Placeholder inheritance: a slide placeholder takes what it does not set (position, geometry, fill,
 * line, body properties, list styles) from the matching layout placeholder, which takes it from the
 * matching master placeholder.
 */
export interface Resolved {
  element: pb.Element;
  /** List styles from the furthest ancestor to the element's own. */
  listStyles: pb.LevelStyle[][];
}

const TITLES = new Set([pb.PlaceholderType.TITLE, pb.PlaceholderType.CENTER_TITLE]);

/** Finds the placeholder an element inherits from: same index first, then same type. */
export function findParent(
  ref: pb.PlaceholderRef,
  candidates: readonly pb.Element[],
  master = false,
): pb.Element | undefined {
  const placeholders = candidates.filter((e) => e.placeholder);
  if (!master) {
    const byIndex = ref.index > 0 ? placeholders.find((e) => e.placeholder?.index === ref.index) : undefined;
    if (byIndex) return byIndex;
    const byType = placeholders.find((e) => e.placeholder?.type === ref.type);
    if (byType) return byType;
  }
  // Masters have one placeholder per kind: titles map to the title, footers to their own, the rest to the body.
  const kind = TITLES.has(ref.type)
    ? pb.PlaceholderType.TITLE
    : ref.type === pb.PlaceholderType.DATE ||
        ref.type === pb.PlaceholderType.FOOTER ||
        ref.type === pb.PlaceholderType.SLIDE_NUMBER
      ? ref.type
      : pb.PlaceholderType.BODY;
  return (
    placeholders.find((e) => e.placeholder?.type === kind) ??
    (TITLES.has(kind) ? placeholders.find((e) => e.placeholder && TITLES.has(e.placeholder.type)) : undefined)
  );
}

/** Resolves an element against its ancestors (nearest first: layout placeholder, then master placeholder). */
export function resolveElement(
  element: pb.Element,
  ancestors: ReadonlyArray<pb.Element | undefined>,
): Resolved {
  const chain = ancestors.filter((a): a is pb.Element => a !== undefined);
  const own = element.kind.case === "shape" ? (element.kind.value.text?.listStyle ?? []) : [];
  const listStyles = [
    ...chain
      .slice()
      .reverse()
      .map((a) => (a.kind.case === "shape" ? (a.kind.value.text?.listStyle ?? []) : [])),
    own,
  ];
  if (!element.placeholder || chain.length === 0) return { element, listStyles };

  const frame = element.frame ?? chain.find((a) => a.frame)?.frame;
  let kind = element.kind;
  if (kind.case === "shape") {
    const shape = kind.value;
    const parents = chain
      .map((a) => (a.kind.case === "shape" ? a.kind.value : undefined))
      .filter((s): s is pb.Shape => !!s);
    const own = shape.text?.body;
    let body = mergeBody([...parents.map((p) => p.text?.body).reverse(), own]);
    // A stored autofit scale belongs to the text it was computed for: never inherited. Imported
    // text that only inherits shrink shows at 100% in PowerPoint until it is edited there.
    if (body) {
      const { fontScale: _scale, lineSpacingReduction: _reduction, ...rest } = body;
      body = { ...rest } as pb.BodyProps;
      if (own?.fontScale !== undefined) {
        body.fontScale = own.fontScale;
        body.lineSpacingReduction = own.lineSpacingReduction ?? 0;
      } else if (
        element.source &&
        own?.autoFit !== pb.AutoFit.SHRINK_TEXT &&
        body.autoFit === pb.AutoFit.SHRINK_TEXT
      ) {
        body.fontScale = 100_000;
        body.lineSpacingReduction = 0;
      }
    }
    const geometryParent =
      shape.preset || shape.custom ? undefined : parents.find((p) => p.preset || p.custom);
    kind = {
      case: "shape",
      value: {
        ...shape,
        // Geometry (a preset or a custom outline) comes whole from the nearest parent that has one.
        preset: shape.preset || (shape.custom ? "" : geometryParent?.preset || ""),
        ...(shape.custom || shape.preset
          ? {}
          : geometryParent?.custom
            ? { custom: geometryParent.custom }
            : {}),
        fill: shape.fill ?? parents.find((p) => p.fill)?.fill,
        line: shape.line ?? parents.find((p) => p.line)?.line,
        effects: shape.effects ?? parents.find((p) => p.effects)?.effects,
        ...(shape.text ? { text: { ...shape.text, body } } : {}),
      },
    };
  }
  return { element: { ...element, ...(frame ? { frame } : {}), kind } as pb.Element, listStyles };
}

/** Merges body properties, later entries overriding earlier ones field by field. */
function mergeBody(list: ReadonlyArray<pb.BodyProps | undefined>): pb.BodyProps | undefined {
  let out: pb.BodyProps | undefined;
  for (const b of list) {
    if (!b) continue;
    if (!out) {
      out = { ...b };
      continue;
    }
    out = {
      ...out,
      ...(b.insetLeft !== undefined ? { insetLeft: b.insetLeft } : {}),
      ...(b.insetTop !== undefined ? { insetTop: b.insetTop } : {}),
      ...(b.insetRight !== undefined ? { insetRight: b.insetRight } : {}),
      ...(b.insetBottom !== undefined ? { insetBottom: b.insetBottom } : {}),
      ...(b.anchor !== pb.VerticalAnchor.UNSPECIFIED ? { anchor: b.anchor } : {}),
      ...(b.noWrap ? { noWrap: true } : {}),
      ...(b.autoFit !== pb.AutoFit.UNSPECIFIED ? { autoFit: b.autoFit } : {}),
      ...(b.columns !== undefined ? { columns: b.columns } : {}),
      ...(b.columnSpacing !== undefined ? { columnSpacing: b.columnSpacing } : {}),
      ...(b.vertical ? { vertical: b.vertical } : {}),
    };
  }
  return out;
}
