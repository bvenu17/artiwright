/**
 * MathML to OMML (Office Math Markup): fractions, scripts, roots, big operators (sums, products,
 * integrals) with limits, fenced groups, matrices, accents, bars and limits, as Office's equation
 * editor builds them. Written from the two specifications; covers what LaTeX produces through temml.
 */

export interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  /** Text content (text nodes have name "#text"). */
  text?: string;
}

/** A small XML reader for MathML (well-formed, no DTD). */
export function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: "#root", attrs: {}, children: [] };
  const stack = [root];
  const re =
    /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const [whole, close, name, attrText, selfClose, text] = m;
    const top = stack[stack.length - 1] as XmlNode;
    if (whole.startsWith("<!--") || whole.startsWith("<?")) continue;
    if (text !== undefined) {
      if (text.trim()) top.children.push({ name: "#text", attrs: {}, children: [], text: decode(text) });
      continue;
    }
    if (close) {
      stack.pop();
      continue;
    }
    const attrs: Record<string, string> = {};
    for (const a of (attrText ?? "").matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g))
      attrs[local(a[1] ?? "")] = decode(a[2] ?? a[3] ?? "");
    const node: XmlNode = { name: local(name ?? ""), attrs, children: [] };
    top.children.push(node);
    if (!selfClose) stack.push(node);
  }
  return root;
}

const local = (name: string) => name.slice(name.indexOf(":") + 1);

function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos|nbsp);/gi, (_, e: string) => {
    const k = e.toLowerCase();
    if (k[0] === "#")
      return String.fromCodePoint(k[1] === "x" ? Number.parseInt(k.slice(2), 16) : Number(k.slice(1)));
    return { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'", nbsp: " " }[k] ?? "";
  });
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const text = (n: XmlNode): string => (n.name === "#text" ? (n.text ?? "") : n.children.map(text).join(""));

/** Operators drawn as n-ary (with limits below and above, or as sub- and superscripts). */
const NARY = new Set(["∑", "∏", "∐", "⋃", "⋂", "⨁", "⨂", "⋁", "⋀", "∫", "∬", "∭", "∮", "∯", "∰"]);
const INTEGRALS = new Set(["∫", "∬", "∭", "∮", "∯", "∰"]);

/** Accent characters as Office's combining forms. */
const ACCENTS: Record<string, string> = {
  "^": "̂",
  ˆ: "̂",
  "~": "̃",
  "˜": "̃",
  "¯": "̅",
  "‾": "̅",
  "→": "⃗",
  "⃗": "⃗",
  "˙": "̇",
  "¨": "̈",
  "´": "́",
  "`": "̀",
  "˘": "̆",
  ˇ: "̌",
};

/** OMML for a MathML document (the children of m:oMath). */
export function mathmlToOmml(mathml: string): string {
  const root = parseXml(mathml);
  const math = find(root, "math") ?? root;
  return sequence(math.children);
}

function find(n: XmlNode, name: string): XmlNode | undefined {
  if (n.name === name) return n;
  for (const c of n.children) {
    const hit = find(c, name);
    if (hit) return hit;
  }
  return undefined;
}

/** Elements that only group their children. */
const GROUPS = new Set(["mrow", "mstyle", "mpadded", "semantics", "mphantom", "menclose", "#root", "math"]);

/** A sequence of elements: fenced groups become m:d, n-ary operators take what follows as operand. */
function sequence(nodes: XmlNode[]): string {
  const items = nodes.filter((n) => n.name !== "annotation" && n.name !== "annotation-xml");
  // A fence pair at both ends: ( … ), [ … ], { … }, | … |.
  const first = items[0];
  const last = items[items.length - 1];
  if (items.length >= 2 && first && last && isFence(first, "prefix") && isFence(last, "postfix")) {
    return delimited(text(first), text(last), items.slice(1, -1));
  }
  let out = "";
  for (let i = 0; i < items.length; i++) {
    const n = items[i] as XmlNode;
    // Display-mode TeX wraps "\sum_{…}^{…}" in its own mrow: look through one-child groups.
    const op = naryOf(unwrap(n));
    if (op) {
      // The operand: the next element (an n-ary operator applies to what follows it).
      const operand = items[i + 1];
      out += nary(op, operand ? [operand] : []);
      if (operand) i++;
      continue;
    }
    out += element(n);
  }
  return out;
}

function unwrap(n: XmlNode): XmlNode {
  return GROUPS.has(n.name) && n.children.length === 1 && n.children[0] ? unwrap(n.children[0]) : n;
}

function isFence(n: XmlNode, form: "prefix" | "postfix"): boolean {
  return (
    n.name === "mo" &&
    (n.attrs.fence === "true" || n.attrs.stretchy === "true") &&
    (n.attrs.form ?? form) === form
  );
}

function delimited(open: string, close: string, inner: XmlNode[]): string {
  const chr = (name: string, c: string) =>
    (c === "(" && name === "begChr") || (c === ")" && name === "endChr")
      ? ""
      : `<m:${name} m:val="${esc(c || " ")}"/>`;
  return `<m:d><m:dPr>${chr("begChr", open)}${chr("endChr", close)}</m:dPr><m:e>${sequence(inner)}</m:e></m:d>`;
}

interface Nary {
  chr: string;
  sub?: XmlNode | undefined;
  sup?: XmlNode | undefined;
  under: boolean;
}

/** An n-ary operator, bare or with limits (msubsup, munderover, …). */
function naryOf(n: XmlNode): Nary | undefined {
  const base = n.children[0];
  if (n.name === "mo" && NARY.has(text(n).trim()))
    return { chr: text(n).trim(), under: !INTEGRALS.has(text(n).trim()) };
  if (!base || base.name !== "mo" || !NARY.has(text(base).trim())) return undefined;
  const chr = text(base).trim();
  const under = n.name.startsWith("mu") || (n.name.startsWith("ms") && !INTEGRALS.has(chr));
  switch (n.name) {
    case "msub":
    case "munder":
      return { chr, sub: n.children[1], under };
    case "msup":
    case "mover":
      return { chr, sup: n.children[1], under };
    case "msubsup":
    case "munderover":
      return { chr, sub: n.children[1], sup: n.children[2], under };
    default:
      return undefined;
  }
}

function nary(op: Nary, operand: XmlNode[]): string {
  const pr = `<m:chr m:val="${esc(op.chr)}"/><m:limLoc m:val="${op.under ? "undOvr" : "subSup"}"/>${op.sub ? "" : '<m:subHide m:val="1"/>'}${op.sup ? "" : '<m:supHide m:val="1"/>'}`;
  return `<m:nary><m:naryPr>${pr}</m:naryPr><m:sub>${op.sub ? element(op.sub) : ""}</m:sub><m:sup>${op.sup ? element(op.sup) : ""}</m:sup><m:e>${sequence(operand)}</m:e></m:nary>`;
}

function element(n: XmlNode): string {
  const c = n.children;
  const arg = (i: number) => (c[i] ? element(c[i] as XmlNode) : "");
  switch (n.name) {
    case "#text":
      return run(n.text ?? "", false);
    case "mi": {
      const t = text(n);
      // Single letters are italic (math variables); names (sin, log) and mathvariant=normal are upright.
      return run(t, t.length > 1 || n.attrs.mathvariant === "normal");
    }
    case "mn":
    case "mo":
      return run(text(n), true);
    case "mtext":
    case "ms":
      return run(text(n), true, true);
    case "mspace":
      return "";
    case "mfrac": {
      const bar =
        n.attrs.linethickness === "0" || n.attrs.linethickness === "0px"
          ? '<m:fPr><m:type m:val="noBar"/></m:fPr>'
          : "";
      return `<m:f>${bar}<m:num>${arg(0)}</m:num><m:den>${arg(1)}</m:den></m:f>`;
    }
    case "msup":
      return `<m:sSup><m:e>${arg(0)}</m:e><m:sup>${arg(1)}</m:sup></m:sSup>`;
    case "msub":
      return `<m:sSub><m:e>${arg(0)}</m:e><m:sub>${arg(1)}</m:sub></m:sSub>`;
    case "msubsup":
      return `<m:sSubSup><m:e>${arg(0)}</m:e><m:sub>${arg(1)}</m:sub><m:sup>${arg(2)}</m:sup></m:sSubSup>`;
    case "msqrt":
      return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${sequence(c)}</m:e></m:rad>`;
    case "mroot":
      return `<m:rad><m:deg>${arg(1)}</m:deg><m:e>${arg(0)}</m:e></m:rad>`;
    case "mover":
    case "munder":
    case "munderover":
      return overUnder(n);
    case "mtable":
      return `<m:m>${c
        .filter((r) => r.name === "mtr" || r.name === "mlabeledtr")
        .map(
          (r) =>
            `<m:mr>${r.children
              .filter((d) => d.name === "mtd")
              .map((d) => `<m:e>${sequence(d.children)}</m:e>`)
              .join("")}</m:mr>`,
        )
        .join("")}</m:m>`;
    case "mfenced":
      return delimited(n.attrs.open ?? "(", n.attrs.close ?? ")", c);
    default:
      return GROUPS.has(n.name) ? sequence(c) : sequence(c);
  }
}

function overUnder(n: XmlNode): string {
  const [base, a, b] = n.children;
  const baseXml = base ? element(base) : "";
  if (n.name === "mover" && a) {
    const mark = text(a).trim();
    const accent = ACCENTS[mark];
    if (accent && (n.attrs.accent === "true" || a.attrs.accent === "true" || mark.length === 1)) {
      if (mark === "¯" || mark === "‾")
        return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${baseXml}</m:e></m:bar>`;
      return `<m:acc><m:accPr><m:chr m:val="${accent}"/></m:accPr><m:e>${baseXml}</m:e></m:acc>`;
    }
    return `<m:limUpp><m:e>${baseXml}</m:e><m:lim>${element(a)}</m:lim></m:limUpp>`;
  }
  if (n.name === "munder" && a) {
    if (/^[_‾¯]$/.test(text(a).trim()))
      return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${baseXml}</m:e></m:bar>`;
    return `<m:limLow><m:e>${baseXml}</m:e><m:lim>${element(a)}</m:lim></m:limLow>`;
  }
  // munderover without an n-ary base: limits below and above.
  return `<m:limUpp><m:e><m:limLow><m:e>${baseXml}</m:e><m:lim>${a ? element(a) : ""}</m:lim></m:limLow></m:e><m:lim>${b ? element(b) : ""}</m:lim></m:limUpp>`;
}

/** A math run: upright text gets m:sty p; plain text (mtext) is "normal text". */
function run(t: string, upright: boolean, plain = false): string {
  if (!t) return "";
  const pr = plain ? "<m:rPr><m:nor/></m:rPr>" : upright ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : "";
  return `<m:r>${pr}<m:t>${esc(t)}</m:t></m:r>`;
}

/** The plain-text form of an equation, for readers that cannot show equations. */
export function mathmlToText(mathml: string): string {
  const linear = (n: XmlNode): string => {
    const c = n.children;
    const at = (i: number) => (c[i] ? linear(c[i] as XmlNode) : "");
    const wrap = (s: string) => (s.length > 1 && !/^[(\[{].*[)\]}]$/.test(s) ? `(${s})` : s);
    switch (n.name) {
      case "#text":
        return n.text ?? "";
      case "mfrac":
        return `${wrap(at(0))}/${wrap(at(1))}`;
      case "msup":
        return `${at(0)}^${wrap(at(1))}`;
      case "msub":
        return `${at(0)}_${wrap(at(1))}`;
      case "msubsup":
      case "munderover":
        return `${at(0)}_${wrap(at(1))}^${wrap(at(2))}`;
      case "munder":
        return `${at(0)}_${wrap(at(1))}`;
      case "mover":
        return `${at(0)}${at(1)}`;
      case "msqrt":
        return `√${wrap(c.map(linear).join(""))}`;
      case "mroot":
        return `${at(1)}√${wrap(at(0))}`;
      case "mtable":
        return `[${c.map((r) => r.children.map(linear).join(", ")).join("; ")}]`;
      case "mspace":
        return " ";
      case "mo": {
        const t = text(n);
        return /^[=<>≤≥±×÷→⇒+−-]$/.test(t) ? ` ${t} ` : t;
      }
      default:
        return c.map(linear).join("");
    }
  };
  return linear(find(parseXml(mathml), "math") ?? parseXml(mathml))
    .replace(/\s+/g, " ")
    .trim();
}
