"""The layout checker finds seeded defects in decks from both systems and stays quiet on clean ones."""

from __future__ import annotations

import subprocess
from pathlib import Path

import pytest
from artiwright import cli_path, node_path

from artiwright_evals.core import run_pptxgenjs
from artiwright_evals.layout import check_layout

TITLE = 's.addText("Quarterly review", { x: 0.5, y: 0.3, w: 9, h: 0.8, fontSize: 28, bold: true });'

PPTXGENJS = {
    "clean": TITLE + 's.addText("Revenue grew 18% year on year", { x: 0.5, y: 1.5, w: 9, h: 1, fontSize: 20 });',
    "overflow": TITLE
    + 's.addText("Revenue grew eighteen percent year on year, well ahead of the plan we set in January, as enterprise deals closed early", { x: 0.5, y: 1.5, w: 3, h: 0.5, fontSize: 20 });',
    "off_slide": TITLE + 's.addText("Footnote", { x: 8.5, y: 5.2, w: 3, h: 0.5, fontSize: 14 });',
    "overlap": TITLE
    + 's.addText("Revenue up 18%", { x: 1, y: 2, w: 5, h: 0.6, fontSize: 24 }); s.addText("Costs flat", { x: 1.3, y: 2.1, w: 5, h: 0.6, fontSize: 24 });',
    "chart_overlap": TITLE
    + 's.addChart(pptx.ChartType.bar, [{ name: "ARR", labels: ["A", "B"], values: [4, 6] }], { x: 0.5, y: 1.2, w: 6, h: 4 }); s.addText("Enterprise leads", { x: 2, y: 3, w: 4, h: 0.6, fontSize: 24 });',
    "placeholder": TITLE + 's.addText("Lorem ipsum dolor sit amet", { x: 0.5, y: 1.5, w: 9, h: 1, fontSize: 20 });',
    "small": TITLE + 's.addText("Source: company filings and analyst estimates", { x: 0.5, y: 5, w: 9, h: 0.3, fontSize: 8 });',
}


def pptxgenjs_deck(tmp_path: Path, name: str) -> Path:
    result = run_pptxgenjs(f"const s = pptx.addSlide(); {PPTXGENJS[name]}", tmp_path / f"{name}.pptx")
    assert result["ok"], result
    return Path(result["path"])


def artiwright_deck(tmp_path: Path, name: str, body: str) -> Path:
    script = tmp_path / f"{name}.mjs"
    script.write_text(f"export default function build({{ Presentation, compose, h, KpiCards, ChartTakeaway }}) {{ const deck = Presentation.create(); {body} return deck; }}")
    out = tmp_path / f"{name}.pptx"
    subprocess.run([node_path(), cli_path(), "run", str(script), "--save", str(out)], check=True, capture_output=True, cwd=tmp_path)
    return out


@pytest.mark.parametrize(
    "name, kind",
    [("overflow", "overflow"), ("off_slide", "off_slide"), ("overlap", "overlap"), ("chart_overlap", "overlap"), ("placeholder", "placeholder")],
)
def test_finds_seeded_pptxgenjs_defects(tmp_path: Path, name: str, kind: str) -> None:
    report = check_layout(pptxgenjs_deck(tmp_path, name))
    assert report["available"]
    assert report["counts"].get(kind, 0) >= 1, report
    # Overflowing text can also run into the title: that overlap is real, so it may come along.
    allowed = {kind, "overlap"} if kind == "overflow" else {kind}
    assert set(report["counts"]) <= allowed, report


def test_clean_pptxgenjs_deck(tmp_path: Path) -> None:
    report = check_layout(pptxgenjs_deck(tmp_path, "clean"))
    assert report["defects"] == 0, report
    assert report["small_text_share"] == 0.0


def test_measures_small_text(tmp_path: Path) -> None:
    report = check_layout(pptxgenjs_deck(tmp_path, "small"))
    assert report["small_text_share"] > 0.3 and report["min_font_pt"] == 8.0


def test_artiwright_decks(tmp_path: Path) -> None:
    clean = artiwright_deck(
        tmp_path,
        "clean",
        'compose(deck.slides.add(), h(KpiCards, { title: "Q3 at a glance", kpis: [{ label: "Revenue", value: "$87M" }, { label: "Margin", value: "71%" }] }));'
        ' compose(deck.slides.add(), h(ChartTakeaway, { title: "Enterprise leads", chart: { type: "bar", categories: ["A", "B"], series: [{ name: "ARR", values: [4, 6] }] }, takeaways: ["A is ahead"] }));',
    )
    assert check_layout(clean)["defects"] == 0
    # A fixed-size box whose text runs past it is an overflow; with "resize shape to fit text"
    # (the text-box default in PowerPoint and Artiwright) the box grows, so only what the text
    # then collides with counts.
    fixed = artiwright_deck(
        tmp_path,
        "fixed",
        'deck.slides.add().shapes.add({ geometry: "textbox", frame: { x: 80, y: 80, w: 240, h: 40 }, textStyle: { size: 26 },'
        ' textBox: { autofit: "none" }, text: "Revenue grew eighteen percent year on year, well ahead of plan" });',
    )
    assert check_layout(fixed)["counts"] == {"overflow": 1}
    grows = artiwright_deck(
        tmp_path,
        "grows",
        'const s = deck.slides.add(); s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 80, w: 240, h: 40 }, textStyle: { size: 26 },'
        ' text: "Revenue grew eighteen percent year on year, well ahead of plan" });'
        ' s.shapes.add({ geometry: "textbox", frame: { x: 80, y: 160, w: 600, h: 40 }, textStyle: { size: 26 }, text: "Costs were flat" });',
    )
    assert check_layout(grows)["counts"] == {"overlap": 1}
