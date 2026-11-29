"""The analyst's tools: SQL over the CSV exports in data/ (DuckDB), and a search of the notes in
data/notes/. In your own app, these are where your warehouse, BI layer or document search go."""

import csv
import re
from functools import cache
from typing import Any

import duckdb
from google.adk.tools import ToolContext

from .config import DATA_DIR, NOTES_DIR, SESSIONS_DIR

MAX_ROWS = 200


@cache
def _db() -> duckdb.DuckDBPyConnection:
    """An in-memory database with one table per CSV, then cut off from the file system: queries can
    read the tables and nothing else."""
    db = duckdb.connect(":memory:")
    for path in sorted(DATA_DIR.glob("*.csv")):
        db.execute(f"CREATE TABLE {path.stem} AS SELECT * FROM read_csv_auto(?, header = true)", [str(path)])
    db.execute("SET enable_external_access = false")
    db.execute("SET lock_configuration = true")
    return db


def schema() -> str:
    """The tables, their columns and the values of the columns people filter on, for the instructions."""
    db = _db()
    lines = []
    for (table,) in db.execute("SELECT table_name FROM information_schema.tables ORDER BY table_name").fetchall():
        rows = db.execute(f"SELECT count(*) FROM {table}").fetchone()[0]
        cols = db.execute(
            "SELECT column_name, data_type FROM information_schema.columns WHERE table_name = ? ORDER BY ordinal_position",
            [table],
        ).fetchall()
        lines.append(f"- {table} ({rows} rows): " + ", ".join(f"{c} {t.lower()}" for c, t in cols))
        for col in ("quarter", "segment", "region", "stage", "type", "department", "health", "close_quarter"):
            if any(c == col for c, _ in cols):
                values = [v for (v,) in db.execute(f"SELECT DISTINCT {col} FROM {table} ORDER BY 1").fetchall()]
                lines.append(f"    {col}: {', '.join(map(str, values))}")
    return "\n".join(lines)


def query_data(sql: str) -> dict[str, Any]:
    """Runs one read-only SQL query (DuckDB dialect) over Brightline's data and returns the rows.
    Tables: revenue (monthly, by segment and region), customers (one row per account), pipeline (one
    row per sales opportunity), headcount (monthly, by department). Amounts are in US dollars.

    Args:
        sql: A single SELECT (or WITH … SELECT) statement. Aggregate in SQL; don't fetch raw rows to add up.
    """
    try:
        # DuckDB's own parser decides: one statement, and a read (a ";" inside a quoted value is fine).
        statements = _db().extract_statements(sql)
        if len(statements) != 1 or statements[0].type != duckdb.StatementType.SELECT:
            return {"error": "Send one SELECT statement (WITH … SELECT is fine)."}
        result = _db().execute(statements[0])
        columns = [d[0] for d in result.description]
        rows = result.fetchmany(MAX_ROWS + 1)
    except duckdb.Error as e:
        return {"error": str(e).splitlines()[0]}
    out: dict[str, Any] = {"columns": columns, "rows": [list(map(_plain, r)) for r in rows[:MAX_ROWS]]}
    if len(rows) > MAX_ROWS:
        out["note"] = f"Only the first {MAX_ROWS} rows; aggregate or filter for the rest."
    return out


def save_table(name: str, sql: str, tool_context: ToolContext) -> dict[str, Any]:
    """Runs one read-only SQL query and saves the result as a table for the document: the document
    agent loads it into the workbook by its path, so the deck's figures come straight from the query.

    Args:
        name: A short title for the table, e.g. "Revenue by quarter". It becomes the sheet name.
        sql: A single SELECT statement whose result is the table, with readable column names.
    """
    result = query_data(sql)
    if "error" in result:
        return result
    folder = SESSIONS_DIR / "_tables" / re.sub(r"[^\w-]", "_", tool_context.session.id)
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{re.sub(r'[^A-Za-z0-9]+', '-', name).strip('-').lower() or 'table'}.csv"
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, lineterminator="\n")
        writer.writerow(result["columns"])
        writer.writerows(result["rows"])
    return {"table": name, "path": str(path), **result}


def _plain(value: Any) -> Any:
    """JSON-friendly values: dates as ISO text, decimals as floats rounded to cents."""
    if hasattr(value, "isoformat"):
        return value.isoformat()
    if isinstance(value, float):
        return round(value, 2)
    return value if isinstance(value, (int, str, type(None))) else float(value)


def _stem(word: str) -> str:
    """A rough word stem, so "renewal" finds "renewals" and "hiring" finds "Hire"."""
    if len(word) > 3 and word.endswith("s") and not word.endswith("ss"):
        word = word[:-1]
    for ending in ("ing", "ed", "e"):
        if word.endswith(ending) and len(word) - len(ending) >= 3:
            return word[: -len(ending)]
    return word


# fmt: off
STOPWORDS = {
    "a", "an", "and", "are", "as", "at", "be", "by", "did", "do", "does", "for", "from", "had", "has",
    "have", "how", "in", "is", "it", "its", "of", "on", "or", "our", "the", "their", "there", "this", "to",
    "us", "was", "we", "were", "what", "when", "where", "which", "who", "why", "will", "with"
}
# fmt: on


def _words(text: str) -> list[str]:
    return [_stem(w) for w in re.findall(r"[a-z0-9$%]+", text.lower())]


def search_notes(query: str) -> dict[str, Any]:
    """Searches the leadership notes (board update, Q4 plan, customer call notes, competitive landscape)
    and returns the sections that best match, with the file each came from.

    Args:
        query: What to look for, in plain words, e.g. "renewals at risk" or "Q4 hiring plan".
    """
    wanted = {w for w in _words(query) if len(w) > 1 and w not in STOPWORDS}
    found = []
    for path in sorted(NOTES_DIR.glob("*.md")):
        title = path.read_text(encoding="utf-8").splitlines()[0].lstrip("# ")
        for section in re.split(r"\n(?=## )", path.read_text(encoding="utf-8")):
            words = _words(section)
            score = (len(wanted & set(words)), sum(words.count(w) for w in wanted))
            if score[0]:
                found.append((score, {"file": path.name, "document": title, "text": section.strip()}))
    found.sort(key=lambda f: f[0], reverse=True)
    return (
        {"sections": [f[1] for f in found[:5]]} if found else {"sections": [], "note": "Nothing in the notes matches."}
    )
