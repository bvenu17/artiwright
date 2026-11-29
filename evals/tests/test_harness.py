"""Offline check of the eval harness: the scripted model plays back the task references through the
real ADK runner, the Artiwright MCP tools, the pptxgenjs baseline and the graders."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import pytest

from artiwright_evals.core import grade, load_tasks
from artiwright_evals.run import main_async


def test_tasks_load() -> None:
    tasks = load_tasks()
    assert len(tasks) == 23
    assert all(t.prompt and (t.facts or t.values) for t in tasks)
    assert {t.id for t in tasks if t.reference} == {"qbr-001", "launch-002", *NEW_FEATURES, *WORKBOOKS, *EDITING}
    assert all(t.input_file and t.input_build for t in tasks if t.id in EDITING)


# Editing tasks: they start from a file the user attaches (built by an Artiwright script).
EDITING = ("edit-201", "template-202", "fix-203", "update-204")


async def test_scripted_run_grades_editing_tasks(tmp_path: Path) -> None:
    args = argparse.Namespace(model="scripted", systems="artiwright,baseline", tasks=",".join(EDITING), out=str(tmp_path), max_llm_calls=10, max_total_tokens=0, price_in=0.75, price_out=3.75)
    run_dir = await main_async(args)
    by = {(r["task"], r["system"]): r for r in json.loads((run_dir / "results.json").read_text())}
    for task in EDITING:
        pw = by[(task, "artiwright")]
        assert pw["pass"], pw
        # The baseline writes new files only, so it sits these out.
        assert by[(task, "baseline")]["skipped"]
    assert by[("edit-201", "artiwright")]["checks"]["kept"] and by[("edit-201", "artiwright")]["checks"]["absent"]
    assert by[("template-202", "artiwright")]["info"]["theme"]["accent1"] == "0F766E"
    assert by[("fix-203", "artiwright")]["checks"]["kept"]


def test_grader_catches_an_untouched_edit(tmp_path: Path) -> None:
    from artiwright_evals.core import build_input, grade_workbook

    task = load_tasks(only=["fix-203"])[0]
    source = build_input(task, tmp_path)
    # Handing the input back unchanged fails: the total still leaves out December.
    result = grade_workbook(task, source, source)
    assert result["checks"]["kept"] and not result["checks"]["values"], result


# Workbook tasks: models, budgets, dashboards and trackers.
WORKBOOKS = ("loan-101", "budget-102", "saas-103", "sales-104", "tracker-105")


async def test_scripted_run_grades_workbooks(tmp_path: Path) -> None:
    args = argparse.Namespace(model="scripted", systems="artiwright,baseline", tasks=",".join(WORKBOOKS), out=str(tmp_path), max_llm_calls=10, max_total_tokens=0, price_in=0.75, price_out=3.75)
    run_dir = await main_async(args)
    by = {(r["task"], r["system"]): r for r in json.loads((run_dir / "results.json").read_text())}
    for task in WORKBOOKS:
        pw = by[(task, "artiwright")]
        assert pw["pass"], pw
    # The ExcelJS baseline's formulas are recomputed by the same engine: its numbers are right too,
    # but it made no Excel table, so that check fails.
    base = by[("budget-102", "baseline")]
    assert base["checks"]["values"] and base["checks"]["no_formula_errors"], base
    assert not base["checks"]["tables"], base


# Tasks for the v0.2 features: Office 2016 and combo charts, diagrams, code and equations.
NEW_FEATURES = ("finance-011", "ops-012", "eng-013", "support-014")


async def test_scripted_run_grades_new_features(tmp_path: Path) -> None:
    args = argparse.Namespace(model="scripted", systems="artiwright,baseline", tasks=",".join(NEW_FEATURES), out=str(tmp_path), max_llm_calls=10, max_total_tokens=0, price_in=0.75, price_out=3.75)
    run_dir = await main_async(args)
    by = {(r["task"], r["system"]): r for r in json.loads((run_dir / "results.json").read_text())}
    for task in NEW_FEATURES:
        pw = by[(task, "artiwright")]
        assert pw["pass"], pw
    info = {t: by[(t, "artiwright")]["info"] for t in NEW_FEATURES}
    assert "waterfall" in info["finance-011"]["chart_kinds"]
    assert {"combo", "histogram"} <= set(info["support-014"]["chart_kinds"])
    assert info["ops-012"]["glued_connectors"] >= 6
    assert info["eng-013"]["equations"] == 1 and info["eng-013"]["code_blocks"] == 1
    # The baseline writes the code in Courier New (that counts) and the equation as plain text (that doesn't).
    base = by[("eng-013", "baseline")]
    assert base["checks"]["code_blocks"] and not base["checks"]["equations"], base


async def test_scripted_run_grades_both_systems(tmp_path: Path) -> None:
    args = argparse.Namespace(model="scripted", systems="artiwright,baseline", tasks="qbr-001,launch-002", out=str(tmp_path), max_llm_calls=10, max_total_tokens=0, price_in=0.75, price_out=3.75)
    run_dir = await main_async(args)
    results = json.loads((run_dir / "results.json").read_text())
    assert len(results) == 4
    by = {(r["task"], r["system"]): r for r in results}
    for task in ("qbr-001", "launch-002"):
        pw = by[(task, "artiwright")]
        assert pw["pass"], pw
        assert pw["tool_calls"] == 3
        base = by[(task, "baseline")]
        assert base["checks"]["produced"] and base["checks"]["opens"], base
        assert pw["info"]["schema_errors"] == 0
    # The QBR baseline puts its KPIs on one line: all facts present, so it passes too.
    assert "| qbr-001 |" in (run_dir / "report.md").read_text()


def test_grader_catches_missing_facts(tmp_path: Path) -> None:
    task = load_tasks(only=["qbr-001"])[0]
    missing = grade(task, tmp_path / "nothing.pptx")
    assert missing == {"pass": False, "checks": {"produced": False}, "info": {}}


async def test_scripted_langgraph_run(tmp_path: Path) -> None:
    pytest.importorskip("langgraph")
    args = argparse.Namespace(model="scripted", systems="langgraph", tasks="qbr-001", out=str(tmp_path), max_llm_calls=10, max_total_tokens=0, price_in=0.75, price_out=3.75)
    run_dir = await main_async(args)
    (result,) = json.loads((run_dir / "results.json").read_text())
    # The same deck as the ADK run, published through the MCP tools from a LangGraph agent.
    assert result["system"] == "langgraph" and result["pass"], result
    assert result["tool_calls"] == 3 and "error" not in result
    assert "| qbr-001 | pass |" in (run_dir / "report.md").read_text()


def test_dates_count_in_any_common_form() -> None:
    from artiwright_evals.core import fact_present

    for written in ("cut-over on 5 december", "dec 5 cut-over", "5 dec.", "december 5th", "on dec. 5"):
        assert fact_present("5 December", written), written
    assert fact_present("14 November", "rehearsal on 14 nov")
    assert not fact_present("5 December", "dec 15 cut-over")
    assert not fact_present("5 December", "15 december")
    assert not fact_present("Northwind", "north wind")


def test_quantities_count_in_any_common_form() -> None:
    from artiwright_evals.core import fact_present

    for written in ("cap of 30 s", "30s cap", "t_cap = 30.0 s", "a 30-second cap", "30 seconds"):
        assert fact_present("30 s", written), written
    assert fact_present("4.2 hours", "median 4.2 h") and fact_present("250 ms", "base 250ms")
    assert not fact_present("30 s", "130 s") and not fact_present("30 s", "30 ms")
    assert not fact_present("4.2 hours", "14.2 hours") and not fact_present("6 days", "6 dollars")
