import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { type ComposeNode, NODE_TYPES, type NodeType } from "./nodes.js";
import { SCHEMAS } from "./schemas.js";

/** A validated node with its path in the tree ("column/grid[2]/text:title"). */
export interface Node {
  type: NodeType;
  props: Record<string, unknown>;
  children: Array<Node | string>;
  path: string;
}

const INLINE = new Set<NodeType>(["run", "span", "br"]);
const TEXTUAL = new Set<NodeType>(["text", "paragraph", "run", "span", "shape"]);
const LEAVES = new Set<NodeType>(["image", "table", "chart", "rule", "spacer", "br"]);

/** Validates a tree: node types, props (strict, with suggestions) and what each node may contain. */
export function normalize(root: unknown): Node {
  return visit(root, "", undefined);
}

function label(node: ComposeNode, index: number | undefined): string {
  const name = (node.props as { name?: string }).name;
  return `${node.type}${index === undefined ? "" : `[${index}]`}${name ? `:${name}` : ""}`;
}

function visit(value: unknown, parentPath: string, index: number | undefined): Node {
  if (!value || typeof value !== "object" || !("type" in value)) {
    throw new TokenError(
      `${parentPath || "compose"}: expected an element such as <column>, got ${typeof value}.`,
      String(value),
    );
  }
  const raw = value as ComposeNode;
  if (!NODE_TYPES.includes(raw.type)) {
    throw new TokenError(
      `${parentPath || "compose"}: unknown element <${String(raw.type)}>.`,
      String(raw.type),
      suggest(String(raw.type), NODE_TYPES),
    );
  }
  const path = parentPath ? `${parentPath}/${label(raw, index)}` : label(raw, undefined);
  checkOptions(`<${raw.type}> at ${path}`, SCHEMAS[raw.type], raw.props ?? {});
  const children = raw.children ?? [];
  if (LEAVES.has(raw.type) && children.length > 0) {
    throw new TokenError(`<${raw.type}> at ${path} takes no children.`, raw.type);
  }
  const out: Array<Node | string> = [];
  children.forEach((child, i) => {
    if (typeof child === "string") {
      // Bare text in a layout container becomes a text box; in text nodes it is a run.
      if (TEXTUAL.has(raw.type)) out.push(child);
      else if (child.trim())
        out.push({ type: "text", props: {}, children: [child], path: `${path}/text[${i}]` });
      return;
    }
    const node = visit(child, path, i);
    if (TEXTUAL.has(raw.type)) {
      const allowed =
        raw.type === "text" || raw.type === "shape"
          ? node.type === "paragraph" || INLINE.has(node.type)
          : INLINE.has(node.type);
      if (!allowed) {
        throw new TokenError(
          `<${raw.type}> at ${path} can hold ${raw.type === "text" || raw.type === "shape" ? "text, <paragraph>, <run> and <br>" : "text, <run> and <br>"}, not <${node.type}>.`,
          node.type,
        );
      }
    } else if (INLINE.has(node.type)) {
      throw new TokenError(`<${node.type}> at ${node.path} must be inside <text> or <paragraph>.`, node.type);
    }
    out.push(node);
  });
  return { type: raw.type, props: { ...(raw.props as Record<string, unknown>) }, children: out, path };
}
