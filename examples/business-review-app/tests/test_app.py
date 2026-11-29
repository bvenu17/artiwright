"""The app end to end with the scripted model: the agents, the SQL and notes tools, Artiwright
building and checking the deck and workbook, ADK's API, downloads and previews all run for real."""

import json
from typing import Any

from fastapi.testclient import TestClient

from app.fast_api_app import app
from app.tools import query_data, search_notes

client = TestClient(app)
USER = "tester"


def chat(session: str, text: str) -> list[dict[str, Any]]:
    body = {
        "appName": "app",
        "userId": USER,
        "sessionId": session,
        "streaming": False,
        "newMessage": {"role": "user", "parts": [{"text": text}]},
    }
    with client.stream("POST", "/run_sse", json=body) as res:
        stream = "".join(res.iter_text())
    return [json.loads(chunk[len("data: ") :]) for chunk in stream.split("\n\n") if chunk.startswith("data: ")]


def new_session() -> str:
    return client.post(f"/apps/app/users/{USER}/sessions", json={}).json()["id"]


def files(events: list[dict[str, Any]]) -> list[str]:
    return [name for e in events for name in ((e.get("actions") or {}).get("artifactDelta") or {})]


def test_answers_questions_from_the_data() -> None:
    events = chat(new_session(), "What was Q3 revenue by segment?")
    replies = [p["text"] for e in events if e["author"] == "analyst" for p in e["content"]["parts"] if p.get("text")]
    assert replies and "Enterprise" in replies[-1] and "revenue" in replies[-1]


def test_makes_a_checked_deck_and_workbook_and_serves_them() -> None:
    session = new_session()
    events = chat(session, "Make a 5-slide Q3 business review deck for the leadership team")
    assert not [e for e in events if e.get("errorMessage")]
    assert files(events) == ["brightline-q3-review.pptx", "brightline-q3-review-data.xlsx"]
    deck = client.get(f"/api/files/{USER}/{session}/brightline-q3-review.pptx")
    assert deck.status_code == 200 and deck.content[:2] == b"PK"
    pages = client.get(f"/api/files/{USER}/{session}/brightline-q3-review.pptx/pages").json()["pages"]
    assert len(pages) == 5 and client.get(pages[0]).headers["content-type"] == "image/png"
    sheets = client.get(f"/api/files/{USER}/{session}/brightline-q3-review-data.xlsx/pages").json()["pages"]
    # Sheets come in workbook order: the tables in the order the brief saved them.
    assert [p.rsplit("/", 1)[1] for p in sheets] == [
        "Revenue_by_quarter.png",
        "Q3_revenue_by_segment.png",
        "Renewals_at_risk.png",
    ]
    # Asking again makes a new version; finalize never overwrites the first.
    again = chat(session, "Make the Q3 review deck again")
    assert files(again) == ["brightline-q3-review-v2.pptx", "brightline-q3-review-v2-data.xlsx"]


def test_serves_only_finished_files() -> None:
    session = new_session()
    assert client.get(f"/api/files/{USER}/{session}/missing.pptx").status_code == 404
    assert client.get(f"/api/files/{USER}/{session}/..%2Fsession.json").status_code == 404


def test_lists_the_data() -> None:
    data = {d["name"]: d for d in client.get("/api/data").json()}
    assert data["revenue.csv"]["rows"] == 216 and data["customers.csv"]["rows"] == 186
    assert data["q4-2026-plan.md"]["kind"] == "note"
    assert client.get("/api/data/pipeline.csv").text.startswith("opportunity_id,")
    assert client.get("/api/data/..%2F..%2Fpyproject.toml").status_code == 404


def test_queries_read_the_data_and_nothing_else() -> None:
    assert query_data("SELECT count(*) AS n FROM customers")["rows"] == [[186]]
    assert "error" in query_data("SELECT * FROM read_csv_auto('/etc/hosts')")
    assert "error" in query_data("DELETE FROM customers")
    assert "error" in query_data("SELECT 1; DROP TABLE customers")
    # A semicolon in a value, and a trailing one, are fine.
    assert query_data("SELECT 'SCIM; EU residency' AS note;")["rows"] == [["SCIM; EU residency"]]
    assert search_notes("renewals at risk")["sections"][0]["file"] in ("q4-2026-plan.md", "customer-calls-q3-2026.md")
