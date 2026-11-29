"""Layout checks for any .pptx, the same for every system under test.

Geometry comes from the file (python-pptx, with positions inherited from layouts and group
transforms applied); where the text actually lands comes from LibreOffice, which renders the deck
to PDF (pdfplumber reads each word's box and size). Neither system's own tooling is used, so a
Artiwright deck and a pptxgenjs deck are judged by one yardstick.

Findings per deck:
- overflow: a text box whose rendered words extend past its frame;
- off_slide: an element (or rendered text) outside the slide;
- overlap: text overlapping other text, or a chart, table or picture;
- placeholder: "Click to add…" or lorem ipsum left in;
- small text: the share of characters under 14 px (10.5 pt), reported as a measure.
"""

from __future__ import annotations

import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

EMU_PER_PT = 12700
TOLERANCE = 3.0  # pt of slack for rendering differences
SMALL_PT = 10.5  # 14 px
FONTS = Path(__file__).resolve().parents[2] / "packages" / "fonts" / "fonts"
PLACEHOLDER_TEXT = re.compile(r"click to (add|edit)|lorem ipsum|dolor sit amet", re.I)


@dataclass
class Box:
    x: float
    y: float
    w: float
    h: float

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def bottom(self) -> float:
        return self.y + self.h

    def intersection(self, other: Box) -> Box:
        x, y = max(self.x, other.x), max(self.y, other.y)
        return Box(x, y, max(0.0, min(self.right, other.right) - x), max(0.0, min(self.bottom, other.bottom) - y))

    def shrink(self, by: float) -> Box:
        return Box(self.x + by, self.y + by, max(0.0, self.w - 2 * by), max(0.0, self.h - 2 * by))


@dataclass
class Item:
    kind: str  # text, chart, table, picture, shape
    name: str
    box: Box
    text: str = ""
    # "resize shape to fit text": PowerPoint grows the box instead of letting text overflow.
    grows: bool = False
    words: list[dict[str, Any]] = field(default_factory=list)

    def ink(self) -> Box | None:
        if not self.words:
            return None
        x0 = min(w["x0"] for w in self.words)
        y0 = min(w["top"] for w in self.words)
        return Box(x0, y0, max(w["x1"] for w in self.words) - x0, max(w["bottom"] for w in self.words) - y0)


def render_pdf(path: Path, out_dir: Path) -> Path | None:
    """The deck as PDF, rendered by LibreOffice (None when LibreOffice is missing or fails)."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    profile = out_dir / "profile"
    # Metric-compatible fonts (Carlito for Calibri, Caladea for Cambria, Liberation for Arial,
    # Times and Courier) in LibreOffice's profile, so text wraps as in PowerPoint rather than in
    # whatever stand-in this machine has. Nothing is installed system-wide.
    fonts = profile / "user" / "fonts"
    fonts.mkdir(parents=True, exist_ok=True)
    for ttf in FONTS.glob("*.ttf"):
        shutil.copy(ttf, fonts / ttf.name)
    try:
        subprocess.run(
            [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(path)],
            capture_output=True,
            timeout=180,
        )
    except subprocess.TimeoutExpired:
        return None
    pdf = out_dir / f"{path.stem}.pdf"
    return pdf if pdf.exists() else None


def _items(slide: Any) -> list[Item]:
    """Every element on the slide with its box in points, groups flattened."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    out: list[Item] = []

    def box_of(shape: Any, transform: tuple[float, float, float, float, float, float]) -> Box | None:
        if shape.left is None or shape.width is None:
            return None
        ox, oy, sx, sy, cx, cy = transform
        x = ox + (shape.left - cx) * sx
        y = oy + (shape.top - cy) * sy
        return Box(x / EMU_PER_PT, y / EMU_PER_PT, shape.width * sx / EMU_PER_PT, shape.height * sy / EMU_PER_PT)

    def walk(shapes: Any, transform: tuple[float, float, float, float, float, float]) -> None:
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                xfrm = shape._element.grpSpPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
                ch_off = xfrm.find("{http://schemas.openxmlformats.org/drawingml/2006/main}chOff")
                ch_ext = xfrm.find("{http://schemas.openxmlformats.org/drawingml/2006/main}chExt")
                cx, cy = int(ch_off.get("x")), int(ch_off.get("y"))
                cw, chh = int(ch_ext.get("cx")) or 1, int(ch_ext.get("cy")) or 1
                outer = box_of(shape, transform)
                if outer is None:
                    continue
                sx = transform[2] * shape.width / cw
                sy = transform[3] * shape.height / chh
                walk(shape.shapes, (outer.x * EMU_PER_PT, outer.y * EMU_PER_PT, sx, sy, cx, cy))
                continue
            box = box_of(shape, transform)
            if box is None:
                continue
            if getattr(shape, "has_chart", False) and shape.has_chart:
                out.append(Item("chart", shape.name, box))
            elif getattr(shape, "has_table", False) and shape.has_table:
                out.append(Item("table", shape.name, box))
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                out.append(Item("picture", shape.name, box))
            elif shape.has_text_frame and shape.text_frame.text.strip():
                grows = shape.text_frame._txBody.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}spAutoFit") is not None
                out.append(Item("text", shape.name, box, shape.text_frame.text, grows=grows))
            else:
                out.append(Item("shape", shape.name, box))

    walk(slide.shapes, (0, 0, 1.0, 1.0, 0, 0))
    return out


def _norm(token: str) -> str:
    return re.sub(r"[^\w%$.,]+", "", token.lower())


def _assign_words(items: list[Item], words: list[dict[str, Any]]) -> None:
    """Gives each text box the rendered words that spell its text, nearest ones first."""
    free = list(range(len(words)))
    for item in (i for i in items if i.kind == "text"):
        for token in item.text.split():
            key = _norm(token)
            if not key:
                continue
            best, best_d = None, None
            for idx in free:
                if _norm(words[idx]["text"]) != key:
                    continue
                w = words[idx]
                cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
                dx = max(item.box.x - cx, 0.0, cx - item.box.right)
                dy = max(item.box.y - cy, 0.0, cy - item.box.bottom)
                d = dx * dx + dy * dy
                if best_d is None or d < best_d:
                    best, best_d = idx, d
            if best is not None and (best_d or 0) < 200.0**2:
                item.words.append(words[best])
                free.remove(best)


def check_layout(path: Path) -> dict[str, Any]:
    """Layout findings for a deck; `available` is False when LibreOffice could not render it."""
    import pdfplumber
    from pptx import Presentation

    prs = Presentation(str(path))
    slide_w, slide_h = prs.slide_width / EMU_PER_PT, prs.slide_height / EMU_PER_PT
    page = Box(0, 0, slide_w, slide_h)
    findings: list[dict[str, Any]] = []
    chars = small = 0
    min_pt: float | None = None
    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = render_pdf(path, Path(tmp))
        if pdf_path is None:
            return {"available": False, "findings": [], "counts": {}}
        with pdfplumber.open(pdf_path) as pdf:
            pages = len(pdf.pages)
            for index, (slide, pg) in enumerate(zip(prs.slides, pdf.pages), start=1):
                scale = pg.width / slide_w if slide_w else 1.0
                words = [
                    {**w, "x0": w["x0"] / scale, "x1": w["x1"] / scale, "top": w["top"] / scale, "bottom": w["bottom"] / scale}
                    for w in pg.extract_words(extra_attrs=["size"])
                ]
                for w in words:
                    n = len(w["text"])
                    chars += n
                    size = w["size"] / scale
                    min_pt = size if min_pt is None else min(min_pt, size)
                    if size < SMALL_PT - 0.05:
                        small += n
                items = _items(slide)
                _assign_words(items, words)

                def add(kind: str, item: Item, **evidence: Any) -> None:
                    findings.append({"slide": index, "kind": kind, "element": item.name, **evidence})

                for item in items:
                    b = item.box
                    outside = max(-b.x, -b.y, b.right - slide_w, b.bottom - slide_h)
                    if outside > TOLERANCE:
                        add("off_slide", item, by_pt=round(outside, 1))
                    if item.kind == "text" and PLACEHOLDER_TEXT.search(item.text):
                        add("placeholder", item)
                    ink = item.ink()
                    if item.kind == "text" and ink is not None:
                        past = max(b.x - ink.x, b.y - ink.y, ink.right - b.right, ink.bottom - b.bottom)
                        if past > TOLERANCE and not item.grows:
                            add("overflow", item, by_pt=round(past, 1))
                        page_past = max(-ink.x, -ink.y, ink.right - slide_w, ink.bottom - slide_h)
                        if page_past > TOLERANCE and outside <= TOLERANCE:
                            add("off_slide", item, text=True, by_pt=round(page_past, 1))
                texts = [(i, i.ink()) for i in items if i.kind == "text" and i.ink() is not None]
                solids = [i for i in items if i.kind in ("chart", "table", "picture")]
                for a_pos, (a, a_ink) in enumerate(texts):
                    a_region = a_ink.shrink(1)  # type: ignore[union-attr]
                    others = [(b, b_ink.shrink(1)) for b, b_ink in texts[a_pos + 1 :]] + [(s, s.box.shrink(2)) for s in solids]  # type: ignore[union-attr]
                    for b, region in others:
                        hit = a_region.intersection(region)
                        if hit.w > 2 and hit.h > 2:
                            add("overlap", a, with_element=b.name, with_kind=b.kind)
    counts: dict[str, int] = {}
    for f in findings:
        counts[f["kind"]] = counts.get(f["kind"], 0) + 1
    return {
        "available": True,
        "pages": pages,
        "findings": findings[:50],
        "counts": counts,
        "defects": sum(counts.get(k, 0) for k in ("overflow", "off_slide", "overlap", "placeholder")),
        "small_text_share": round(small / chars, 3) if chars else 0.0,
        "min_font_pt": round(min_pt, 1) if min_pt is not None else None,
    }
