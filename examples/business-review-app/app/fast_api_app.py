"""The server: ADK's standard API for the agents (sessions, /run_sse, artifacts), kept on disk under
app/.adk so chats and files survive a restart, plus what the web app needs on top:

    GET /api/data                                     the datasets the agents read
    GET /api/data/{name}                              one of them, as text
    GET /api/files/{user}/{session}/{name}            a finished deck or workbook, to download
    GET /api/files/{user}/{session}/{name}/pages      its pages as images (rendered by Artiwright)

and the built web app (frontend/dist) at /. Start it with `make dev` or:

    uv run uvicorn app.fast_api_app:app --port 8000
"""

import csv
import json
import subprocess
import threading
from pathlib import Path

from artiwright import session_id
from artiwright.server import cli_path, node_path
from fastapi import HTTPException
from fastapi.responses import FileResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles
from google.adk.cli.fast_api import get_fast_api_app

from .config import DATA_DIR, NOTES_DIR, ROOT, SESSIONS_DIR

app = get_fast_api_app(
    agents_dir=str(ROOT),
    web=False,
    # The web app in development (Vite), on whatever local port it starts.
    allow_origins=[r"regex:http://(localhost|127\.0\.0\.1):\d+"],
)

DESCRIPTIONS = {
    "revenue.csv": "Monthly revenue and ARR movements by segment and region, from the finance system.",
    "customers.csv": "Every customer account: ARR, seats, renewal date and health, from the CRM.",
    "pipeline.csv": "Sales opportunities with stage, amount and close date, from the CRM.",
    "headcount.csv": "Monthly headcount, payroll and operating expenses by department, from HR and finance.",
}


def _datasets() -> dict[str, Path]:
    return {p.name: p for p in [*sorted(DATA_DIR.glob("*.csv")), *sorted(NOTES_DIR.glob("*.md"))]}


@app.get("/api/data")
def list_data() -> list[dict]:
    out = []
    for name, path in _datasets().items():
        if path.suffix == ".csv":
            with path.open(encoding="utf-8") as f:
                rows = list(csv.reader(f))
            out.append(
                {
                    "name": name,
                    "kind": "table",
                    "description": DESCRIPTIONS.get(name, ""),
                    "columns": rows[0],
                    "rows": len(rows) - 1,
                    "preview": rows[1:9],
                }
            )
        else:
            text = path.read_text(encoding="utf-8")
            out.append(
                {
                    "name": name,
                    "kind": "note",
                    "title": text.splitlines()[0].lstrip("# "),
                    "description": next((line.strip("*") for line in text.splitlines()[1:] if line.strip()), ""),
                    "words": len(text.split()),
                }
            )
    return out


@app.get("/api/data/{name}")
def read_data(name: str) -> PlainTextResponse:
    path = _datasets().get(name)
    if not path:
        raise HTTPException(404, "No such dataset")
    return PlainTextResponse(path.read_text(encoding="utf-8"))


def _output(user: str, session: str, name: str) -> Path:
    """A finished file in the chat's Artiwright session folder (where finalize saves it)."""
    outputs = (SESSIONS_DIR / session_id(f"{user}-{session}") / "outputs").resolve()
    path = (outputs / name).resolve()
    if path.parent != outputs or not path.is_file() or path.suffix.lower() not in (".pptx", ".xlsx"):
        raise HTTPException(404, "No such file")
    return path


@app.get("/api/files/{user}/{session}/{name}")
def download(user: str, session: str, name: str) -> FileResponse:
    return FileResponse(_output(user, session, name), filename=name)


_render_lock = threading.Lock()


@app.get("/api/files/{user}/{session}/{name}/pages")
def pages(user: str, session: str, name: str) -> dict:
    """Renders the file's slides (or sheets) to PNGs once per version, and lists their URLs."""
    path = _output(user, session, name)
    stamp = f"{path.stat().st_mtime_ns:x}"
    folder = path.parent.parent / ".previews" / f"{path.name}.{stamp}"
    with _render_lock:
        if not (folder / "pages.json").is_file():
            folder.mkdir(parents=True, exist_ok=True)
            # Sheets are small (just the used cells), so they're drawn at twice the density.
            density = ["--scale", "2"] if path.suffix.lower() == ".xlsx" else []
            done = subprocess.run(
                [node_path(), cli_path(), "render", str(path), "--out", str(folder), *density],
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
            if done.returncode != 0:
                raise HTTPException(500, "Could not render the file")
            # The CLI lists the images in slide or sheet order.
            files = json.loads(done.stdout.strip().splitlines()[-1])["files"]
            (folder / "pages.json").write_text(json.dumps([Path(f).name for f in files]))
    images = json.loads((folder / "pages.json").read_text())
    return {"pages": [f"/api/files/{user}/{session}/{name}/pages/{stamp}/{image}" for image in images]}


@app.get("/api/files/{user}/{session}/{name}/pages/{stamp}/{image}")
def page(user: str, session: str, name: str, stamp: str, image: str) -> FileResponse:
    path = _output(user, session, name)
    folder = (path.parent.parent / ".previews" / f"{path.name}.{stamp}").resolve()
    file = (folder / image).resolve()
    if file.parent != folder or file.suffix != ".png" or not file.is_file():
        raise HTTPException(404, "No such page")
    return FileResponse(file, headers={"Cache-Control": "public, max-age=31536000, immutable"})


# The built web app, when there is one (`make build`); in development Vite serves it on port 5173.
_dist = ROOT / "frontend" / "dist"
if _dist.is_dir():
    app.mount("/", StaticFiles(directory=_dist, html=True), name="web")
