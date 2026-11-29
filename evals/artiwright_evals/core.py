"""Tasks, the pptxgenjs baseline tool, graders and a scripted model for offline runs."""

from __future__ import annotations

import json
import re
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, AsyncGenerator

import yaml
from artiwright import cli_path, node_path

EVALS = Path(__file__).resolve().parent.parent
REPO = EVALS.parent


@dataclass
class Task:
    id: str
    title: str
    prompt: str
    slides: tuple[int, int]
    native_charts: int = 0
    native_tables: int = 0
    facts: list[str] = field(default_factory=list)
    chart_kinds: list[str] = field(default_factory=list)
    connectors: int = 0
    equations: int = 0
    code_blocks: int = 0
    # Workbooks: kind "workbook", and what the file must hold.
    kind: str = "presentation"
    sheets: list[str] = field(default_factory=list)
    values: list[dict[str, Any]] = field(default_factory=list)
    tables: int = 0
    conditional_formats: int = 0
    validations: int = 0
    formatted: float = 0.0
    reference: dict[str, str] = field(default_factory=dict)
    # Editing tasks: a file the user attaches (built by an Artiwright script), and what must change or stay.
    input_file: str = ""
    input_build: str = ""
    input_template: bool = False
    absent: list[str] = field(default_factory=list)
    keep_slides: list[int] = field(default_factory=list)
    theme: dict[str, str] = field(default_factory=dict)
    keep_cells: list[str] = field(default_factory=list)


def load_tasks(folder: Path = EVALS / "tasks", only: list[str] | None = None) -> list[Task]:
    tasks = []
    for path in sorted(folder.glob("*.yaml")):
        raw = yaml.safe_load(path.read_text())
        expect = raw.get("expect", {})
        task = Task(
            id=raw["id"],
            title=raw["title"],
            prompt=raw["prompt"].strip(),
            slides=tuple(expect.get("slides", [1, 99])),  # type: ignore[arg-type]
            native_charts=expect.get("nativeCharts", 0),
            native_tables=expect.get("nativeTables", 0),
            facts=[str(f) for f in expect.get("facts", [])],
            chart_kinds=list(expect.get("chartKinds", [])),
            connectors=expect.get("connectors", 0),
            equations=expect.get("equations", 0),
            code_blocks=expect.get("codeBlocks", 0),
            kind=raw.get("kind", "presentation"),
            sheets=[str(s) for s in expect.get("sheets", [])],
            values=list(expect.get("values", [])),
            tables=expect.get("tables", 0),
            conditional_formats=expect.get("conditionalFormats", 0),
            validations=expect.get("validations", 0),
            formatted=float(expect.get("formatted", 0)),
            reference=raw.get("reference", {}),
            input_file=raw.get("input", {}).get("file", ""),
            input_build=raw.get("input", {}).get("build", ""),
            input_template=bool(raw.get("input", {}).get("template", False)),
            absent=[str(f) for f in expect.get("absent", [])],
            keep_slides=list(expect.get("keepSlides", [])),
            theme={k: str(v) for k, v in expect.get("theme", {}).items()},
            keep_cells=[str(c) for c in expect.get("keepCells", [])],
        )
        if not only or task.id in only:
            tasks.append(task)
    return tasks


# ---------------------------------------------------------------- input files


def build_input(task: Task, folder: Path) -> Path:
    """Builds an editing task's input file with the Artiwright CLI (a script whose default export
    receives the library and returns the deck or workbook)."""
    folder.mkdir(parents=True, exist_ok=True)
    out = folder / task.input_file
    if out.exists():
        return out
    script = folder / f"{task.id}-input.mjs"
    script.write_text(f"export default async (lib) => {{\n{task.input_build}\n}};\n")
    done = subprocess.run([node_path(), cli_path(), "run", str(script), "--save", str(out)], capture_output=True, text=True, timeout=180)
    if done.returncode != 0 or not out.exists():
        raise RuntimeError(f"building {task.input_file} failed: {(done.stderr or done.stdout).strip()[-1500:]}")
    return out


def slide_texts(path: Path) -> list[str]:
    """Each slide's text, in slide order (presentation.xml's list), whitespace collapsed."""
    with zipfile.ZipFile(path) as z:
        pres = z.read("ppt/presentation.xml").decode("utf-8", "replace")
        rels = z.read("ppt/_rels/presentation.xml.rels").decode("utf-8", "replace")
        targets = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels) + [(b, a) for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels)])
        out = []
        for rid in re.findall(r'<p:sldId [^>]*r:id="([^"]+)"', pres):
            target = targets.get(rid, "")
            name = "ppt/" + target.lstrip("/").removeprefix("ppt/")
            xml = z.read(name).decode("utf-8", "replace")
            out.append(" ".join(" ".join(re.findall(r"<a:t>([^<]*)</a:t>", xml)).split()))
        return out


def theme_of(path: Path) -> dict[str, str]:
    """The first theme's accent1 color and fonts."""
    with zipfile.ZipFile(path) as z:
        name = next(n for n in sorted(z.namelist()) if re.match(r"ppt/theme/theme\d+\.xml$", n))
        xml = z.read(name).decode("utf-8", "replace")
    accent = re.search(r"<a:accent1>\s*<a:srgbClr val=\"([0-9A-Fa-f]{6})\"", xml)
    major = re.search(r"<a:majorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
    minor = re.search(r"<a:minorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
    return {
        "accent1": accent.group(1).upper() if accent else "",
        "headingFont": major.group(1) if major else "",
        "bodyFont": minor.group(1) if minor else "",
    }


# ---------------------------------------------------------------- the baseline


def run_pptxgenjs(code: str, out: Path) -> dict[str, Any]:
    """Runs agent-written pptxgenjs code in a Node process that can read only pptxgenjs and write only `out`'s folder."""
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        code_file = Path(tmp) / "code.js"
        code_file.write_text(code)
        runner = EVALS / "baseline" / "run-pptxgenjs.mjs"
        args = [
            node_path(),
            "--permission",
            f"--allow-fs-read={EVALS}",
            f"--allow-fs-read={REPO / 'node_modules'}",
            f"--allow-fs-read={tmp}",
            f"--allow-fs-write={out.parent.resolve()}",
            str(runner),
            str(code_file),
            str(out.resolve()),
        ]
        try:
            done = subprocess.run(args, capture_output=True, text=True, timeout=120, env={"PATH": "/usr/bin:/bin"})
        except subprocess.TimeoutExpired:
            return {"ok": False, "error": "The code ran longer than 120 s."}
    lines = [line for line in done.stdout.strip().splitlines() if line.startswith("{")]
    if not lines:
        return {"ok": False, "error": (done.stderr or "no output").strip()[-1500:]}
    return json.loads(lines[-1])


def run_exceljs(code: str, out: Path) -> dict[str, Any]:
    """Runs agent-written ExcelJS code in a Node process that can read only exceljs and write only `out`'s folder."""
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        code_file = Path(tmp) / "code.js"
        code_file.write_text(code)
        args = [
            node_path(),
            "--permission",
            f"--allow-fs-read={EVALS}",
            f"--allow-fs-read={REPO / 'node_modules'}",
            f"--allow-fs-read={tmp}",
            f"--allow-fs-write={out.parent.resolve()}",
            str(EVALS / "baseline" / "run-exceljs.mjs"),
            str(code_file),
            str(out.resolve()),
        ]
        try:
            done = subprocess.run(args, capture_output=True, text=True, timeout=120, env={"PATH": "/usr/bin:/bin"})
        except subprocess.TimeoutExpired:
            return {"ok": False, "error": "The code ran longer than 120 s."}
    lines = [line for line in done.stdout.strip().splitlines() if line.startswith("{")]
    if not lines:
        return {"ok": False, "error": (done.stderr or "no output").strip()[-1500:]}
    return json.loads(lines[-1])


BASELINE_XLSX_INSTRUCTION = """You make Excel workbooks by writing ExcelJS (v4) code for the run_exceljs tool.
The code is the body of an async function with `workbook` (a new ExcelJS.Workbook) and `ExcelJS` in scope:
`const ws = workbook.addWorksheet("Model"); ws.getCell("A1").value = "Revenue"; ws.getCell("B2").value = { formula: "SUM(B3:B9)" };`
Use formulas ({ formula: "…" }) for anything computed, cell.numFmt for number formats, ws.addTable for tables,
ws.addConditionalFormatting and cell.dataValidation for rules. Each call to run_exceljs writes the whole workbook
again from scratch, so include every sheet each time. When the workbook is complete, tell the user what it contains."""


BASELINE_INSTRUCTION = """You make PowerPoint decks by writing pptxgenjs (v4) code for the run_pptxgenjs tool.
The code is the body of an async function with `pptx` (a PptxGenJS instance, 16:9, 10 x 5.625 inches) in scope:
`const s = pptx.addSlide(); s.addText("Title", { x: 0.5, y: 0.3, w: 9, h: 0.8, fontSize: 28, bold: true });`
Use s.addChart(pptx.ChartType.bar | line | pie | …, [{ name, labels, values }], { x, y, w, h }) for native charts and
s.addTable(rows, { x, y, w }) for tables. Each call to run_pptxgenjs writes the whole deck again from scratch, so
include every slide each time. When the deck is complete, tell the user what it contains."""


# ---------------------------------------------------------------- graders


def _parts(path: Path) -> tuple[list[str], list[str]]:
    """The slide XML and the chart XML (classic and Office 2016) of a deck, wherever the parts live."""
    slides, charts = [], []
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            if not (name.startswith("ppt/") and name.endswith(".xml")):
                continue
            xml = z.read(name).decode("utf-8", "replace")
            if re.match(r"ppt/slides/slide\d+\.xml$", name):
                slides.append(xml)
            elif re.search(r"<(c|cx):chartSpace\b", xml[:1000]):
                charts.append(xml)
    return slides, charts


def deck_text(path: Path) -> str:
    """All text on the slides and in chart titles and categories."""
    slides, charts = _parts(path)
    out = []
    for xml in slides + charts:
        out += re.findall(r"<a:t>([^<]*)</a:t>", xml) + re.findall(r"<(?:c|cx):v>([^<]*)</(?:c|cx):v>", xml)
        out += re.findall(r"<cx:pt [^>]*>([^<]*)</cx:pt>", xml)
    return " ".join(out)


# Office 2016 chart layouts by their names in the file (histogram and pareto share clusteredColumn).
CHARTEX_KINDS = {"waterfall": "waterfall", "funnel": "funnel", "treemap": "treemap", "sunburst": "sunburst", "boxWhisker": "boxWhisker", "regionMap": "map"}
MONOSPACE = re.compile(r"courier|consolas|menlo|monaco|mono(?!type)|source code|fira code|lucida console|lucida sans typewriter", re.I)


def chart_kinds(path: Path) -> set[str]:
    """The native chart types in a deck: "column", "bar", "line", … for classic charts, "combo" when
    one chart mixes types, and "waterfall", "histogram", "pareto", … for Office 2016 charts."""
    kinds: set[str] = set()
    for xml in _parts(path)[1]:
        layouts = set(re.findall(r'layoutId="([A-Za-z]+)"', xml))
        if layouts:
            kinds |= {CHARTEX_KINDS[k] for k in layouts if k in CHARTEX_KINDS}
            if "paretoLine" in layouts:
                kinds.add("pareto")
            elif "clusteredColumn" in layouts:
                kinds.add("histogram")
            continue
        plots = re.findall(r"<c:([a-zA-Z0-9]+)Chart>(.*?)</c:\1Chart>", xml, re.S)
        for name, body in plots:
            kind = name.lower()
            if kind in ("bar", "bar3d"):
                direction = re.search(r'<c:barDir val="(\w+)"', body)
                kind = "column" if direction and direction.group(1) == "col" else "bar"
            kinds.add(kind)
        if len(plots) > 1:
            kinds.add("combo")
    return kinds


def glued_connectors(path: Path) -> int:
    """Connectors attached to a shape at both ends, so they follow the shapes when they move."""
    count = 0
    for xml in _parts(path)[0]:
        for body in re.findall(r"<p:cxnSp\b.*?</p:cxnSp>", xml, re.S):
            count += "<a:stCxn " in body and "<a:endCxn " in body
    return count


def native_equations(path: Path) -> int:
    """Office equations (editable in PowerPoint's equation editor), not pictures or plain text."""
    return sum(len(re.findall(r"<a14:m\b", xml)) for xml in _parts(path)[0])


def code_blocks(path: Path) -> int:
    """Text shapes that hold three or more lines set in a monospaced font."""
    count = 0
    for xml in _parts(path)[0]:
        for body in re.findall(r"<p:sp\b.*?</p:sp>", xml, re.S):
            fonts = re.findall(r'<a:latin typeface="([^"]*)"', body)
            lines = [p for p in re.findall(r"<a:p\b.*?</a:p>", body, re.S) if "<a:t>" in p]
            count += bool(fonts) and all(MONOSPACE.search(f) for f in fonts) and len(lines) >= 3
    return count


MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"]


UNITS = {
    "ms": "ms|msec|milliseconds?",
    "s": "s|sec|secs|seconds?",
    "min": "min|mins|minutes?",
    "hours": "h|hrs?|hours?",
    "days": "d|days?",
}


def fact_present(fact: str, text: str) -> bool:
    """Whether the deck states the fact. Dates count in any common form: "5 December" also matches
    "December 5", "5 Dec" and "Dec 5" (a deck that writes the date differently still states it).
    Quantities count with any spacing and unit spelling: "30 s" also matches "30s", "30.0 s" and
    "30 seconds"."""
    fact = fact.lower()
    q = re.fullmatch(r"(\d[\d,]*)(\.\d+)? ?([a-z]+)", fact)
    unit = next((u for u, names in UNITS.items() if q and re.fullmatch(names, q.group(3))), None)
    if q and unit:
        number = re.escape(q.group(1)) + (re.escape(q.group(2)) + "0*" if q.group(2) else r"(?:\.0+)?")
        return re.search(rf"(?<![\d.,]){number}[ -]?(?:{UNITS[unit]})\b", text) is not None
    m = re.fullmatch(r"(\d{1,2}) ([a-z]+)|([a-z]+) (\d{1,2})", fact)
    day, month = ((m.group(1), m.group(2)) if m.group(1) else (m.group(4), m.group(3))) if m else ("", "")
    if month not in MONTHS:
        return fact in text
    # Dates match on word boundaries, so "15 December" does not count as "5 December".
    names = "|".join({month, month[:3], "sept"} if month == "september" else {month, month[:3]})
    pattern = rf"\b(?:{day}(?:st|nd|rd|th)?\s+(?:{names})\.?|(?:{names})\.?\s+{day}(?:st|nd|rd|th)?)\b"
    return re.search(pattern, text) is not None


def grade(task: Task, path: Path | None, lint_errors: int | None = None, input_path: Path | None = None) -> dict[str, Any]:
    """Scores a finished deck: it opens cleanly, has the slides, native charts and tables asked for, and says the facts."""
    checks: dict[str, bool] = {}
    info: dict[str, Any] = {}
    if path is None or not path.exists():
        return {"pass": False, "checks": {"produced": False}, "info": {}}
    checks["produced"] = True
    done = subprocess.run([node_path(), cli_path(), "validate", str(path)], capture_output=True, text=True, timeout=120)
    report = json.loads(done.stdout) if done.stdout.strip().startswith("{") else {"valid": False}
    info.update({k: report.get(k) for k in ("slides", "charts", "tables", "codes", "problems")})
    # Strict schema errors (Open XML SDK) are reported, not graded: PowerPoint opens many such files.
    info["schema_errors"] = report.get("errors")
    slides = report.get("slides") or 0
    from .layout import check_layout

    layout = check_layout(path)
    opened = layout.get("pages") if layout.get("available") else None
    info["libreoffice_pages"] = opened
    # Opens: the package reads back without structural problems and LibreOffice renders every slide.
    # Duplicate shape ids and schema errors are reported, not failed: PowerPoint opens such files.
    # Problems that break a deck (unreadable, missing slides or chart parts) do fail it.
    breaking = [p for p in (report.get("problems") or []) if p != "package/duplicate-shape-id"]
    checks["opens"] = bool(report.get("slides")) and not breaking and (opened is None or opened == slides)
    if layout.get("available"):
        info["layout"] = {k: layout[k] for k in ("counts", "defects", "small_text_share", "min_font_pt")}
        info["layout_findings"] = layout["findings"][:20]
        # Judged the same way for every system: no overflow, off-slide, overlap or placeholder text.
        checks["layout_clean"] = layout["defects"] == 0
    checks["slide_count"] = task.slides[0] <= slides <= task.slides[1]
    if task.native_charts:
        checks["native_charts"] = (report.get("charts") or 0) >= task.native_charts
    if task.native_tables:
        checks["native_tables"] = (report.get("tables") or 0) >= task.native_tables
    if task.chart_kinds:
        kinds = chart_kinds(path)
        info["chart_kinds"] = sorted(kinds)
        checks["chart_kinds"] = all(k in kinds for k in task.chart_kinds)
    if task.connectors:
        info["glued_connectors"] = glued_connectors(path)
        checks["connectors"] = info["glued_connectors"] >= task.connectors
    if task.equations:
        info["equations"] = native_equations(path)
        checks["equations"] = info["equations"] >= task.equations
    if task.code_blocks:
        info["code_blocks"] = code_blocks(path)
        checks["code_blocks"] = info["code_blocks"] >= task.code_blocks
    text = deck_text(path).lower()
    missing = [f for f in task.facts if not fact_present(f, text)]
    info["missing_facts"] = missing
    checks["facts"] = not missing
    if task.absent:
        stale = [f for f in task.absent if fact_present(f, text)]
        info["stale_facts"] = stale
        checks["absent"] = not stale
    if task.keep_slides and input_path is not None:
        # Slides the task leaves alone must still be in the deck, word for word.
        before, after = slide_texts(input_path), set(slide_texts(path))
        lost = [i for i in task.keep_slides if i <= len(before) and before[i - 1] not in after]
        info["changed_slides"] = lost
        checks["kept"] = not lost
    if task.theme:
        theme = theme_of(path)
        info["theme"] = theme
        checks["theme"] = all(theme.get(k, "").lower() == v.lower() for k, v in task.theme.items())
    if lint_errors is not None:
        # Artiwright's own lint (finalize blocks on its errors): reported, not graded, so both
        # systems pass or fail on the same checks.
        info["finalized"] = True
    return {"pass": all(checks.values()), "checks": checks, "info": info}


# ---------------------------------------------------------------- workbooks


def _serial(value: Any) -> Any:
    """Dates as Excel serial numbers, like the cells hold them."""
    import datetime as dt

    if isinstance(value, dt.datetime):
        return (value - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    if isinstance(value, dt.date):
        return (value - dt.date(1899, 12, 30)).days
    return value


def read_workbook(path: Path) -> dict[str, Any]:
    """Every sheet's values and formulas, names and tables, read with openpyxl."""
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=False)
    sheets = []
    tables = []
    formats: list[str] = []
    for ws in wb.worksheets:
        cells = []
        # Cells an array formula fills hold its last results: they belong to the formula, not the sheet.
        spilled: set[tuple[int, int]] = set()
        for row in ws.iter_rows():
            for c in row:
                if hasattr(c.value, "text") and getattr(c.value, "ref", None):
                    from openpyxl.utils.cell import range_boundaries

                    left, top, right, bottom = range_boundaries(c.value.ref)
                    spilled |= {(r, k) for r in range(top, bottom + 1) for k in range(left, right + 1) if (r, k) != (c.row, c.column)}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None or (c.row, c.column) in spilled:
                    continue
                formula = None
                if hasattr(v, "text"):  # ArrayFormula
                    formula = v.text
                    v = None
                elif isinstance(v, str) and v.startswith("=") and len(v) > 1:
                    formula, v = v, None
                v = _serial(v)
                if not isinstance(v, (int, float, str, bool)) and v is not None:
                    v = str(v)
                cells.append([c.row - 1, c.column - 1, v, formula])
                if formula or isinstance(v, (int, float)) and not isinstance(v, bool):
                    formats.append(c.number_format or "General")
        sheets.append({"name": ws.title, "cells": cells})
        for t in ws.tables.values():
            cols = [col.name for col in t.tableColumns]
            tables.append({"sheet": ws.title, "name": t.name, "ref": t.ref, "columns": cols, "totals": bool(t.totalsRowCount)})
    names = []
    try:
        for name, dn in wb.defined_names.items():
            names.append({"name": name, "refersTo": dn.attr_text})
    except AttributeError:  # older openpyxl
        for dn in wb.defined_names.definedName:
            names.append({"name": dn.name, "refersTo": dn.attr_text})
    for ws in wb.worksheets:
        for name, dn in getattr(ws, "defined_names", {}).items():
            names.append({"name": name, "refersTo": dn.attr_text, "sheet": ws.title})
    return {"sheets": sheets, "names": names, "tables": tables, "formats": formats}


def computed_values(book: dict[str, Any]) -> dict[str, Any]:
    """Recomputes every formula with Artiwright's engine (the same for every system)."""
    done = subprocess.run(
        [node_path(), str(EVALS / "workbook-values.mjs")],
        input=json.dumps(book),
        capture_output=True,
        text=True,
        timeout=180,
    )
    if done.returncode != 0:
        raise RuntimeError((done.stderr or "workbook-values failed").strip()[-1500:])
    return json.loads(done.stdout)


def _xml_count(path: Path, pattern: str, parts: str) -> int:
    count = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if re.match(parts, name):
                count += len(re.findall(pattern, z.read(name).decode("utf-8", "replace")))
    return count


def _cells_in(book: dict[str, Any], ref: str) -> dict[tuple[int, int], tuple[Any, Any]]:
    """The values and formulas of a range like "Inputs!A1:B4" (0-based row, column)."""
    from openpyxl.utils.cell import range_boundaries

    sheet, cells = ref.rsplit("!", 1)
    left, top, right, bottom = range_boundaries(cells)
    rows = next((s["cells"] for s in book["sheets"] if s["name"].lower() == sheet.strip("'").lower()), [])
    return {(r, c): (v, f) for r, c, v, f in rows if top - 1 <= r <= bottom - 1 and left - 1 <= c <= right - 1}


def _looks_in(path: Path, ref: str) -> dict[tuple[int, int], tuple[Any, ...]]:
    """Number format, bold and fill color of every cell in a range."""
    from openpyxl import load_workbook

    sheet, cells = ref.rsplit("!", 1)
    ws = load_workbook(path)[sheet.strip("'")]
    found = ws[cells]
    rows = ((found,),) if not isinstance(found, tuple) else found
    return {
        (c.row, c.column): (c.number_format, bool(c.font and c.font.b), getattr(getattr(c.fill, "fgColor", None), "rgb", None))
        for row in rows
        for c in (row if isinstance(row, tuple) else (row,))
    }


def grade_workbook(task: Task, path: Path | None, input_path: Path | None = None) -> dict[str, Any]:
    """Scores a workbook: it opens cleanly, has the sheets and parts asked for, its key numbers come
    from live formulas with the right values, no formula shows an error, and numbers are formatted."""
    checks: dict[str, bool] = {}
    info: dict[str, Any] = {}
    if path is None or not path.exists():
        return {"pass": False, "checks": {"produced": False}, "info": {}}
    checks["produced"] = True
    done = subprocess.run([node_path(), cli_path(), "validate", str(path)], capture_output=True, text=True, timeout=120)
    report = json.loads(done.stdout) if done.stdout.strip().startswith("{") else {"valid": False}
    info["schema_errors"] = report.get("errors")
    try:
        book = read_workbook(path)
        values = computed_values(book)
    except Exception as e:  # unreadable is a result
        info["read_error"] = str(e)[:500]
        checks["opens"] = False
        return {"pass": False, "checks": checks, "info": info}
    checks["opens"] = True
    names = [s["name"].lower() for s in book["sheets"]]
    if task.sheets:
        missing = [s for s in task.sheets if s.lower() not in names]
        info["missing_sheets"] = missing
        checks["sheets"] = not missing
    errors = {k: v for k, v in values.items() if isinstance(v, dict) and "error" in v}
    info["formula_cells"] = len(values)
    info["formula_errors"] = dict(list(errors.items())[:10])
    checks["no_formula_errors"] = not errors
    numbers = [v for v in values.values() if isinstance(v, (int, float)) and not isinstance(v, bool)]
    missing_values = []
    for want in task.values:
        target = float(want["equals"])
        tol = float(want.get("tolerance", max(1e-6, abs(target) * 1e-4)))
        hit = any(abs(n - target) <= tol or (want.get("abs") and abs(abs(n) - abs(target)) <= tol) for n in numbers)
        if not hit:
            missing_values.append(want.get("label", target))
    info["missing_values"] = missing_values
    checks["values"] = not missing_values
    if task.native_charts:
        charts = _xml_count(path, r"<c:chartSpace\b|<cx:chartSpace\b", r"xl/.*\.xml$")
        info["charts"] = charts
        checks["native_charts"] = charts >= task.native_charts
    if task.tables:
        info["tables"] = len(book["tables"])
        checks["tables"] = len(book["tables"]) >= task.tables
    if task.conditional_formats:
        n = _xml_count(path, r"<(?:\w+:)?cfRule\b", r"xl/worksheets/[^/]+\.xml$")
        info["conditional_formats"] = n
        checks["conditional_formats"] = n >= task.conditional_formats
    if task.validations:
        n = _xml_count(path, r"<(?:\w+:)?dataValidation\s", r"xl/worksheets/[^/]+\.xml$")
        info["validations"] = n
        checks["validations"] = n >= task.validations
    if task.keep_cells and input_path is not None:
        # Cells the task leaves alone keep their values, formulas and look.
        before = read_workbook(input_path)
        changed = []
        for ref in task.keep_cells:
            if _cells_in(before, ref) != _cells_in(book, ref) or _looks_in(input_path, ref) != _looks_in(path, ref):
                changed.append(ref)
        info["changed_cells"] = changed
        checks["kept"] = not changed
    if task.formatted:
        fmts = book["formats"]
        share = sum(1 for f in fmts if f and f != "General") / max(1, len(fmts))
        info["formatted_share"] = round(share, 2)
        checks["formatted"] = share >= task.formatted
    return {"pass": all(checks.values()), "checks": checks, "info": info}


# ---------------------------------------------------------------- scripted model (offline runs)


def scripted_model(steps: list[tuple[str, Any]]) -> Any:
    """An ADK model that plays back `steps`: ("call", name, args) tool calls, then ("text", reply).

    It lets the harness run end to end (runner, tools, sessions, artifacts, graders) without an API key.
    """
    from google.adk.models.base_llm import BaseLlm
    from google.adk.models.llm_response import LlmResponse
    from google.genai import types

    class ScriptedLlm(BaseLlm):
        script: list[Any] = []

        async def generate_content_async(self, llm_request: Any, stream: bool = False) -> AsyncGenerator[Any, None]:
            answered = sum(1 for c in llm_request.contents for p in (c.parts or []) if p.function_response)
            step = self.script[min(answered, len(self.script) - 1)]
            if step[0] == "call":
                part = types.Part(function_call=types.FunctionCall(name=step[1], args=step[2]))
            else:
                part = types.Part(text=step[1])
            yield LlmResponse(content=types.Content(role="model", parts=[part]))

    return ScriptedLlm(model="scripted", script=steps)
