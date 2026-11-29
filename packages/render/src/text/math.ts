import type { RenderContext } from "../host.js";
import type { RunStyle } from "./style.js";

/**
 * Draws Office equations (OMML) for previews: fractions on the math axis, scripts, radicals,
 * n-ary operators with limits, stretched delimiters, matrices, accents, bars and limits, in the
 * paragraph's font. Close to PowerPoint's layout, not a full TeX engine.
 */
export interface MathBox {
  w: number;
  /** Above the baseline. */
  ascent: number;
  /** Below the baseline. */
  descent: number;
  draw(ctx: RenderContext, x: number, baseline: number): void;
}

interface Node {
  name: string;
  attrs: Record<string, string>;
  children: Node[];
  text?: string;
}

interface Env {
  ctx: RenderContext;
  style: RunStyle;
  family: string;
  color: string;
}

export function layoutMath(
  ctx: RenderContext,
  omml: string,
  style: RunStyle,
  family: string,
  sizePx: number,
  color: string,
): MathBox {
  const root = parse(`<root>${omml}</root>`);
  return seq(root.children, { ctx, style, family, color }, sizePx);
}

// ------------------------------------------------------------------ parsing

function parse(xml: string): Node {
  const root: Node = { name: "#root", attrs: {}, children: [] };
  const stack = [root];
  const re = /<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const [, close, name, attrText, selfClose, text] = m;
    const top = stack[stack.length - 1] as Node;
    if (text !== undefined) {
      top.children.push({ name: "#text", attrs: {}, children: [], text: decode(text) });
      continue;
    }
    if (close) {
      stack.pop();
      continue;
    }
    const attrs: Record<string, string> = {};
    for (const a of (attrText ?? "").matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
      const key = a[1] ?? "";
      attrs[key.slice(key.indexOf(":") + 1)] = decode(a[2] ?? a[3] ?? "");
    }
    const n: Node = { name: (name ?? "").slice((name ?? "").indexOf(":") + 1), attrs, children: [] };
    top.children.push(n);
    if (!selfClose) stack.push(n);
  }
  return root;
}

function decode(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (_, e: string) => {
    const k = e.toLowerCase();
    if (k[0] === "#")
      return String.fromCodePoint(k[1] === "x" ? Number.parseInt(k.slice(2), 16) : Number(k.slice(1)));
    return { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" }[k] ?? "";
  });
}

const child = (n: Node, name: string) => n.children.find((c) => c.name === name);
const prop = (n: Node, pr: string, name: string) =>
  child(child(n, pr) ?? { name: "", attrs: {}, children: [] }, name)?.attrs.val;

// ------------------------------------------------------------------ boxes

const empty = (): MathBox => ({ w: 0, ascent: 0, descent: 0, draw() {} });

function textBox(t: string, env: Env, size: number, italic: boolean): MathBox {
  const { ctx } = env;
  const font = `${italic ? "italic " : ""}${env.style.bold ? "bold " : ""}${size.toFixed(2)}px "${env.family}"`;
  ctx.font = font;
  ctx.letterSpacing = "0px";
  const m = ctx.measureText(t);
  return {
    w: m.width,
    ascent: Math.max(m.actualBoundingBoxAscent, size * 0.7),
    descent: Math.max(m.actualBoundingBoxDescent, size * 0.2),
    draw(c, x, baseline) {
      c.font = font;
      c.letterSpacing = "0px";
      c.fillStyle = env.color;
      c.textAlign = "left";
      c.textBaseline = "alphabetic";
      c.fillText(t, x, baseline);
    },
  };
}

/** Boxes side by side on one baseline. */
function row(boxes: MathBox[]): MathBox {
  const list = boxes.filter((b) => b.w > 0 || b.ascent > 0);
  return {
    w: list.reduce((s, b) => s + b.w, 0),
    ascent: Math.max(0, ...list.map((b) => b.ascent)),
    descent: Math.max(0, ...list.map((b) => b.descent)),
    draw(ctx, x, baseline) {
      let at = x;
      for (const b of list) {
        b.draw(ctx, at, baseline);
        at += b.w;
      }
    },
  };
}

const RELATIONS = /^[=<>≤≥≠≈≡∼→←⇒⇔∈∉⊂⊆±∓+−×÷·]$/;

function seq(nodes: Node[], env: Env, size: number): MathBox {
  return row(
    nodes.map((n, i) => {
      // A sign at the start of a group is unary (−b): no operator spacing.
      if (i === 0 && n.name === "r" && /^[−+±-]$/.test(runText(n).trim()))
        return textBox(runText(n), env, size, false);
      return element(n, env, size);
    }),
  );
}

function runText(n: Node): string {
  return n.children
    .filter((c) => c.name === "t")
    .map((c) => c.children.map((x) => x.text ?? "").join(""))
    .join("");
}

/** The math axis (fraction bars, operator centers), above the baseline. */
const axis = (size: number) => size * 0.27;

function element(n: Node, env: Env, size: number): MathBox {
  const arg = (name: string, s = size) => {
    const c = child(n, name);
    return c ? seq(c.children, env, s) : empty();
  };
  switch (n.name) {
    case "r": {
      const t = n.children
        .filter((c) => c.name === "t")
        .map((c) => c.children.map((x) => x.text ?? "").join(""))
        .join("");
      const upright =
        prop(n, "rPr", "sty") === "p" ||
        !!child(child(n, "rPr") ?? { name: "", attrs: {}, children: [] }, "nor");
      const italic = !upright && /^[A-Za-z]$/u.test(t);
      const b = textBox(t, env, size, italic);
      if (RELATIONS.test(t.trim())) {
        const gap = size * 0.22;
        return { ...b, w: b.w + gap * 2, draw: (c, x, y) => b.draw(c, x + gap, y) };
      }
      return b;
    }
    case "f": {
      const inner = size > 20 ? size : size * 0.85;
      const num = arg("num", inner);
      const den = arg("den", inner);
      const pad = size * 0.12;
      const w = Math.max(num.w, den.w) + pad * 2;
      const a = axis(size);
      const bar = Math.max(1, size / 22);
      const noBar = prop(n, "fPr", "type") === "noBar";
      return {
        w,
        ascent: a + bar / 2 + pad + num.descent + num.ascent,
        descent: -a + bar / 2 + pad + den.ascent + den.descent,
        draw(c, x, y) {
          num.draw(c, x + (w - num.w) / 2, y - a - bar / 2 - pad - num.descent);
          den.draw(c, x + (w - den.w) / 2, y - a + bar / 2 + pad + den.ascent);
          if (!noBar) {
            c.fillStyle = env.color;
            c.fillRect(x + pad / 2, y - a - bar / 2, w - pad, bar);
          }
        },
      };
    }
    case "sSup":
    case "sSub":
    case "sSubSup": {
      const base = arg("e");
      const sup = n.name === "sSub" ? empty() : arg("sup", size * 0.7);
      const sub = n.name === "sSup" ? empty() : arg("sub", size * 0.7);
      return scripts(base, sub, sup, size);
    }
    case "rad": {
      const body = arg("e");
      const deg = prop(n, "radPr", "degHide") === "1" ? empty() : arg("deg", size * 0.6);
      const gap = size * 0.12;
      const sign = size * 0.6;
      const top = body.ascent + gap * 1.5;
      const lead = Math.max(0, deg.w - sign * 0.4);
      return {
        w: lead + sign + body.w + gap,
        ascent: top + 1,
        descent: body.descent,
        draw(c, x, y) {
          const sx = x + lead;
          c.strokeStyle = env.color;
          c.lineWidth = Math.max(1, size / 22);
          c.beginPath();
          c.moveTo(sx, y - axis(size) * 0.9);
          c.lineTo(sx + sign * 0.25, y - axis(size) * 1.3);
          c.lineTo(sx + sign * 0.55, y + body.descent);
          c.lineTo(sx + sign, y - top);
          c.lineTo(sx + sign + body.w + gap, y - top);
          c.stroke();
          deg.draw(c, x, y - axis(size) * 1.4);
          body.draw(c, sx + sign + gap / 2, y);
        },
      };
    }
    case "nary": {
      const chr = prop(n, "naryPr", "chr") ?? "∫";
      const under = prop(n, "naryPr", "limLoc") === "undOvr";
      const op = textBox(chr, env, size * 1.5, false);
      const opBox: MathBox = {
        ...op,
        // Centered on the math axis.
        ascent: op.ascent / 2 + op.descent / 2 + axis(size) + size * 0.25,
        descent: op.ascent / 2 + op.descent / 2 - axis(size) + size * 0.1,
        draw: (c, x, y) => op.draw(c, x, y + (op.ascent - op.descent) / 2 - axis(size) - size * 0.08),
      };
      const sub = prop(n, "naryPr", "subHide") === "1" ? empty() : arg("sub", size * 0.7);
      const sup = prop(n, "naryPr", "supHide") === "1" ? empty() : arg("sup", size * 0.7);
      const body = arg("e");
      const opWithLimits = under ? stack(opBox, sup, sub, size * 0.08) : scripts(opBox, sub, sup, size);
      return row([opWithLimits, { ...empty(), w: size * 0.15 }, body]);
    }
    case "d": {
      const open = prop(n, "dPr", "begChr") ?? "(";
      const close = prop(n, "dPr", "endChr") ?? ")";
      const body = row(n.children.filter((c) => c.name === "e").map((e) => seq(e.children, env, size)));
      return delimit(open, close, body, env, size);
    }
    case "m": {
      const rows = n.children
        .filter((c) => c.name === "mr")
        .map((r) => r.children.filter((c) => c.name === "e").map((e) => seq(e.children, env, size)));
      const cols = Math.max(0, ...rows.map((r) => r.length));
      const colW = Array.from({ length: cols }, (_, j) => Math.max(0, ...rows.map((r) => r[j]?.w ?? 0)));
      const rowH = rows.map((r) => ({
        a: Math.max(size * 0.7, ...r.map((b) => b.ascent)),
        d: Math.max(size * 0.2, ...r.map((b) => b.descent)),
      }));
      const cgap = size * 0.8;
      const rgap = size * 0.25;
      const w = colW.reduce((s, v) => s + v, 0) + cgap * Math.max(0, cols - 1);
      const h = rowH.reduce((s, r) => s + r.a + r.d, 0) + rgap * Math.max(0, rows.length - 1);
      const a = axis(size);
      return {
        w,
        ascent: h / 2 + a,
        descent: h / 2 - a,
        draw(c, x, y) {
          let top = y - a - h / 2;
          rows.forEach((r, i) => {
            const rh = rowH[i] as { a: number; d: number };
            let cx = x;
            r.forEach((b, j) => {
              const cw = colW[j] ?? 0;
              b.draw(c, cx + (cw - b.w) / 2, top + rh.a);
              cx += cw + cgap;
            });
            top += rh.a + rh.d + rgap;
          });
        },
      };
    }
    case "acc": {
      const chr = prop(n, "accPr", "chr") ?? "̂";
      const mark =
        { "̂": "ˆ", "̃": "˜", "̅": "¯", "⃗": "→", "̇": "˙", "̈": "¨", "́": "´", "̀": "`", "̆": "˘", "̌": "ˇ" }[chr] ??
        chr;
      const base = arg("e");
      const accent = textBox(mark, env, mark === "→" ? size * 0.6 : size, false);
      return {
        w: Math.max(base.w, accent.w * 0.8),
        ascent: base.ascent + size * 0.35,
        descent: base.descent,
        draw(c, x, y) {
          base.draw(c, x, y);
          accent.draw(
            c,
            x + (base.w - accent.w) / 2 + size * 0.05,
            y - base.ascent + size * (mark === "→" ? 0.05 : 0.55),
          );
        },
      };
    }
    case "bar": {
      const base = arg("e");
      const top = prop(n, "barPr", "pos") !== "bot";
      const t = Math.max(1, size / 22);
      return {
        ...base,
        ascent: base.ascent + (top ? size * 0.15 : 0),
        descent: base.descent + (top ? 0 : size * 0.15),
        draw(c, x, y) {
          base.draw(c, x, y);
          c.fillStyle = env.color;
          c.fillRect(x, top ? y - base.ascent - size * 0.1 : y + base.descent + size * 0.05, base.w, t);
        },
      };
    }
    case "limLow":
    case "limUpp": {
      const base = arg("e");
      const lim = arg("lim", size * 0.7);
      return n.name === "limLow"
        ? stack(base, empty(), lim, size * 0.05)
        : stack(base, lim, empty(), size * 0.05);
    }
    case "#text":
      return empty();
    default:
      return seq(n.children, env, size);
  }
}

function scripts(base: MathBox, sub: MathBox, sup: MathBox, size: number): MathBox {
  const up = Math.max(size * 0.45, base.ascent - sup.descent - size * 0.15);
  const down = Math.max(size * 0.2, base.descent + sub.ascent * 0.5);
  const sw = Math.max(sub.w, sup.w);
  return {
    w: base.w + sw + (sw ? size * 0.05 : 0),
    ascent: Math.max(base.ascent, sup.w ? up + sup.ascent : 0),
    descent: Math.max(base.descent, sub.w ? down + sub.descent : 0),
    draw(c, x, y) {
      base.draw(c, x, y);
      if (sup.w) sup.draw(c, x + base.w + size * 0.05, y - up);
      if (sub.w) sub.draw(c, x + base.w + size * 0.05, y + down);
    },
  };
}

/** A box with limits centered above and below. */
function stack(base: MathBox, over: MathBox, under: MathBox, gap: number): MathBox {
  const w = Math.max(base.w, over.w, under.w);
  return {
    w,
    ascent: base.ascent + (over.w ? gap + over.descent + over.ascent : 0),
    descent: base.descent + (under.w ? gap + under.ascent + under.descent : 0),
    draw(c, x, y) {
      base.draw(c, x + (w - base.w) / 2, y);
      if (over.w) over.draw(c, x + (w - over.w) / 2, y - base.ascent - gap - over.descent);
      if (under.w) under.draw(c, x + (w - under.w) / 2, y + base.descent + gap + under.ascent);
    },
  };
}

/** Delimiters stretched to the content's height. */
function delimit(open: string, close: string, body: MathBox, env: Env, size: number): MathBox {
  const h = Math.max(size * 1.05, body.ascent + body.descent + size * 0.15);
  const scale = h / (size * 1.05);
  const glyph = (ch: string) => {
    if (!ch) return { ...empty(), w: 0 };
    const t = textBox(ch, env, size, false);
    return { w: t.w * Math.min(1.4, Math.sqrt(scale)), t };
  };
  const o = glyph(open);
  const cl = glyph(close);
  const mid = (body.ascent - body.descent) / 2;
  return {
    w: o.w + body.w + cl.w,
    ascent: Math.max(body.ascent, h / 2 + mid),
    descent: Math.max(body.descent, h / 2 - mid),
    draw(c, x, y) {
      const draw = (g: typeof o, gx: number) => {
        if (!("t" in g) || !g.t) return;
        c.save();
        // Scale vertically about the content's middle.
        c.translate(gx, y - mid);
        c.scale(g.w / Math.max(1, g.t.w), scale);
        g.t.draw(c, 0, (g.t.ascent - g.t.descent) / 2);
        c.restore();
      };
      draw(o, x);
      body.draw(c, x + o.w, y);
      draw(cl, x + o.w + body.w);
    },
  };
}
