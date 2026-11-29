import type { Child, ComposeNode, IntrinsicProps, NodeType } from "./nodes.js";
import { checkRecipeProps } from "./recipe-check.js";

/**
 * JSX runtime for compose trees (`jsxImportSource: "@artiwright/compose"`). Elements become plain
 * objects; function components run immediately. There is no React and no rendering here.
 */
export const Fragment = Symbol.for("artiwright.compose.fragment");

type Component<P> = (props: P) => Child;

export function jsx(
  type: NodeType | typeof Fragment | Component<never>,
  props: Record<string, unknown>,
  _key?: unknown,
): Child {
  const { children, ...rest } = props ?? {};
  if (type === Fragment) return flatten(children as Child);
  if (typeof type === "function") {
    checkRecipeProps(type, props);
    return (type as Component<Record<string, unknown>>)(props);
  }
  return { type, props: rest, children: flatten(children as Child) } as ComposeNode;
}

export const jsxs = jsx;
export const jsxDEV = jsx;

/**
 * Plain-function form, for scripts without a JSX build step: `h("column", { gap: 16 }, h("text", {}, "Hi"))`.
 * Components (recipes included) work too: `h(TitleSlide, { title: "Q3" })`.
 */
export function h<T extends NodeType>(
  type: T,
  props: Omit<IntrinsicProps[T], "children"> | null,
  ...children: Child[]
): ComposeNode<T>;
export function h<P>(type: Component<P>, props: P, ...children: Child[]): Child;
export function h(type: typeof Fragment, props: null, ...children: Child[]): Child;
export function h(
  type: NodeType | Component<never> | typeof Fragment,
  props: unknown,
  ...children: Child[]
): Child {
  if (type === Fragment) return flatten(children);
  if (typeof type === "function") {
    const all = {
      ...((props ?? {}) as object),
      ...(children.length ? { children: children.length === 1 ? children[0] : children } : {}),
    };
    checkRecipeProps(type, all);
    return (type as Component<Record<string, unknown>>)(all);
  }
  return { type, props: (props ?? {}) as ComposeNode["props"], children: flatten(children) } as ComposeNode;
}

/** Flattens arrays and fragments; drops null, undefined and booleans; keeps text as strings. */
export function flatten(child: Child): Array<ComposeNode | string> {
  if (child === null || child === undefined || typeof child === "boolean") return [];
  if (Array.isArray(child)) return child.flatMap(flatten);
  if (typeof child === "number") return [String(child)];
  return [child];
}

export declare namespace JSX {
  type Element = ComposeNode;
  // Components may return any child: an element, text, an array, or nothing.
  // biome-ignore lint/suspicious/noExplicitAny: component props are checked by their own signature.
  type ElementType = NodeType | ((props: any) => Child);
  interface ElementChildrenAttribute {
    children: unknown;
  }
  type IntrinsicElements = { [K in NodeType]: IntrinsicProps[K] & { key?: string | number } };
}
