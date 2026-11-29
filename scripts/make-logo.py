"""Builds the Artiwright logo files: the Active Cell mark (a cell frame with its selection handle) and
the wordmark in Instrument Sans SemiBold, outlined so the files look the same everywhere.

Static SVGs, animated SVGs (the handle steps through the file types; respects reduced motion) and
GIFs, in light and dark.
Usage: python3 scripts/make-logo.py docs/images path/to/instrument-sans-latin-600-normal.woff
(needs fontTools, Pillow and rsvg-convert; the font is the OFL-licensed @fontsource/instrument-sans)
"""
import io
import subprocess
import sys
from pathlib import Path

from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont
from PIL import Image

OUT = Path(sys.argv[1])
FONT = TTFont(sys.argv[2])
OUT.mkdir(parents=True, exist_ok=True)

THEMES = {
    "light": {"ink": "#22162B", "handle": "#D2401C", "bg": "#FFFFFF",
              "types": ["#D2401C", "#107C41", "#185ABD", "#C81E1E"]},
    "dark": {"ink": "#F3F0F5", "handle": "#FF6A3D", "bg": "#110E14",
             "types": ["#FF6A3D", "#3DBA78", "#5B9CF5", "#F25555"]},
}

# The mark on a 16-unit grid: every edge lands on a whole pixel at 16 and 32 px.
FRAME = ("M4 2h6a2 2 0 0 1 2 2v6a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2z "
         "M4.75 4h4.5a.75.75 0 0 1 .75.75v4.5a.75.75 0 0 1-.75.75h-4.5A.75.75 0 0 1 4 9.25v-4.5A.75.75 0 0 1 4.75 4z")


def mark(ink: str, handle: str, unit: float, x: float = 0, y: float = 0, handle_class: str = "") -> str:
    cls = f' class="{handle_class}"' if handle_class else ""
    return (f'<g transform="translate({x} {y}) scale({unit})">'
            '<mask id="cut"><rect width="16" height="16" fill="#fff"/><rect x="9" y="9" width="7" height="7" rx="2" fill="#000"/></mask>'
            f'<path mask="url(#cut)" fill-rule="evenodd" fill="{ink}" d="{FRAME}"/>'
            f'<rect{cls} x="10" y="10" width="4" height="4" rx="1" fill="{handle}"/></g>')


def kerning() -> dict[tuple[str, str], int]:
    """Pair kerning from GPOS (formats 1 and 2), by glyph name."""
    pairs: dict[tuple[str, str], int] = {}
    for lookup in FONT["GPOS"].table.LookupList.Lookup:
        for sub in lookup.SubTable:
            if lookup.LookupType == 9:
                sub = sub.ExtSubTable
            if getattr(sub, "LookupType", lookup.LookupType) != 2:
                continue
            firsts = sub.Coverage.glyphs
            if sub.Format == 1:
                for first, pset in zip(firsts, sub.PairSet):
                    for rec in pset.PairValueRecord:
                        adv = getattr(rec.Value1, "XAdvance", 0) or 0
                        pairs.setdefault((first, rec.SecondGlyph), adv)
            elif sub.Format == 2:
                c1, c2 = sub.ClassDef1.classDefs, sub.ClassDef2.classDefs
                for first in firsts:
                    row = sub.Class1Record[c1.get(first, 0)].Class2Record
                    for second in FONT.getGlyphOrder():
                        adv = getattr(row[c2.get(second, 0)].Value1, "XAdvance", 0) or 0
                        if adv:
                            pairs.setdefault((first, second), adv)
    return pairs


def wordmark(text: str, size: float, x: float, baseline: float, fill: str, tracking: float = -0.015) -> tuple[str, float]:
    """The text as one outlined path, kerned and tracked; returns the path and the end x."""
    glyphs = FONT.getGlyphSet()
    cmap = FONT.getBestCmap()
    hmtx = FONT["hmtx"]
    upem = FONT["head"].unitsPerEm
    scale = size / upem
    kern = kerning()
    names = [cmap[ord(c)] for c in text]
    pen = SVGPathPen(glyphs)
    cursor = 0.0
    for i, name in enumerate(names):
        glyphs[name].draw(TransformPen(pen, (scale, 0, 0, -scale, x + cursor * scale, baseline)))
        cursor += hmtx[name][0] + tracking * upem
        if i + 1 < len(names):
            cursor += kern.get((name, names[i + 1]), 0)
    return f'<path fill="{fill}" d="{pen.getCommands()}"/>', x + cursor * scale


def lockup(theme: dict, animated: bool) -> str:
    size = 64  # wordmark size, px
    cap = FONT["OS/2"].sCapHeight * size / FONT["head"].unitsPerEm
    unit = cap * 1.25 / 12  # the mark's drawn 12 units are a little taller than the capitals
    mark_px = 16 * unit
    baseline = mark_px / 2 + cap / 2
    text, end = wordmark("Artiwright", size, mark_px + 0.22 * size, baseline, theme["ink"])
    width, height = round(end + 4), round(mark_px)
    style = ""
    if animated:
        t = theme["types"]
        style = ("<style>.h{animation:h 8s steps(1,end) infinite}"
                 f"@keyframes h{{0%{{fill:{t[0]}}}25%{{fill:{t[1]}}}50%{{fill:{t[2]}}}75%{{fill:{t[3]}}}}}"
                 "@media (prefers-reduced-motion:reduce){.h{animation:none}}</style>")
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}" '
            f'role="img" aria-label="Artiwright">{style}{mark(theme["ink"], theme["handle"], unit, handle_class="h" if animated else "")}{text}</svg>')


def write(name: str, svg: str) -> None:
    (OUT / name).write_text(svg + "\n")
    print(OUT / name)


def gif(name: str, theme: dict) -> None:
    """The animated lockup as a GIF, one frame per file type, on the theme's background."""
    frames = []
    for color in theme["types"]:
        svg = lockup({**theme, "handle": color}, animated=False)
        png = subprocess.run(["rsvg-convert", "-z", "2", "-b", theme["bg"]], input=svg.encode(), capture_output=True, check=True).stdout
        frames.append(Image.open(io.BytesIO(png)).convert("RGB"))
    frames[0].save(OUT / name, save_all=True, append_images=frames[1:], duration=2000, loop=0)
    print(OUT / name)


for mode, theme in THEMES.items():
    suffix = "" if mode == "light" else "-dark"
    write(f"artiwright-mark{suffix}.svg",
          f'<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64" viewBox="0 0 16 16" role="img" aria-label="Artiwright">{mark(theme["ink"], theme["handle"], 1)}</svg>')
    write(f"artiwright-logo{suffix}.svg", lockup(theme, animated=False))
    write(f"artiwright-logo-animated{suffix}.svg", lockup(theme, animated=True))
    gif(f"artiwright-logo-animated{suffix}.gif", theme)
