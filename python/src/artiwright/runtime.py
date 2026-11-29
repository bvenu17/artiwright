"""Finds Node.js and the Artiwright JavaScript package, installing the latter on first use.

Order of preference:

1. ``ARTIWRIGHT_CLI``: path to an existing ``artiwright`` ``cli.js`` (a checkout or an install).
2. The package bundled in this wheel (``_vendor/artiwright-*.tgz``), installed with npm into
   ``$ARTIWRIGHT_HOME`` (default ``~/.cache/artiwright``) the first time it is needed.

Node comes from ``ARTIWRIGHT_NODE``, else the ``nodejs-wheel-binaries`` dependency, else ``node``
on the PATH. Node 22 or later is required.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

__all__ = ["cli_path", "node_path", "ensure_installed", "main", "RuntimeNotReady"]

_VENDOR = Path(__file__).parent / "_vendor"


class RuntimeNotReady(RuntimeError):
    """Node or the Artiwright JavaScript package is missing, with a fix in the message."""


def node_path() -> str:
    """The Node.js executable to run the server with."""
    explicit = os.environ.get("ARTIWRIGHT_NODE")
    candidates = [explicit] if explicit else []
    try:
        import nodejs_wheel  # type: ignore[import-untyped]

        bundled = Path(nodejs_wheel.__file__).parent / "bin" / ("node.exe" if sys.platform == "win32" else "node")
        candidates.append(str(bundled))
    except ImportError:
        pass
    candidates.append(shutil.which("node") or "")
    for candidate in candidates:
        if candidate and Path(candidate).exists() and _node_major(candidate) >= 22:
            return candidate
    raise RuntimeNotReady(
        "Artiwright needs Node.js 22 or later. Install the `nodejs-wheel-binaries` package "
        "(a dependency of artiwright) or set ARTIWRIGHT_NODE to a node executable."
    )


def _node_major(node: str) -> int:
    try:
        out = subprocess.run([node, "--version"], capture_output=True, text=True, timeout=30).stdout
    except (OSError, subprocess.SubprocessError):
        return 0
    match = re.match(r"v(\d+)", out.strip())
    return int(match.group(1)) if match else 0


def _bundled_tarball() -> Path | None:
    tarballs = sorted(_VENDOR.glob("artiwright-*.tgz"))
    return tarballs[-1] if tarballs else None


def _home() -> Path:
    return Path(os.environ.get("ARTIWRIGHT_HOME", Path.home() / ".cache" / "artiwright"))


def _npm_cli(node: str) -> list[str]:
    """npm as `node npm-cli.js`, so it runs with the same Node (the wheel's npm script uses PATH)."""
    root = Path(node).resolve().parent.parent
    for candidate in (root / "lib" / "node_modules" / "npm" / "bin" / "npm-cli.js", root / "node_modules" / "npm" / "bin" / "npm-cli.js"):
        if candidate.exists():
            return [node, str(candidate)]
    npm = shutil.which("npm")
    if npm:
        return [npm]
    raise RuntimeNotReady("npm was not found next to Node; set ARTIWRIGHT_CLI to an installed artiwright cli.js.")


def ensure_installed(quiet: bool = True) -> Path:
    """Installs the bundled JavaScript package (once per version) and returns its cli.js."""
    tarball = _bundled_tarball()
    if tarball is None:
        raise RuntimeNotReady(
            "This artiwright wheel has no bundled JavaScript package. Build one with "
            "`pnpm pack:local && pnpm python:vendor`, or set ARTIWRIGHT_CLI."
        )
    # Keyed by content, so a rebuilt tarball with the same version number installs afresh.
    digest = hashlib.sha256(tarball.read_bytes()).hexdigest()[:12]
    version = tarball.stem.removeprefix("artiwright-")
    prefix = _home() / "js" / f"{version}-{digest}"
    cli = prefix / "node_modules" / "artiwright" / "dist" / "cli.js"
    if cli.exists():
        return cli
    prefix.mkdir(parents=True, exist_ok=True)
    (prefix / "package.json").write_text(json.dumps({"name": "artiwright-runtime", "private": True}))
    node = node_path()
    env = {**os.environ, "PATH": f"{Path(node).parent}{os.pathsep}{os.environ.get('PATH', '')}"}
    result = subprocess.run(
        # The tarball's npm-shrinkwrap.json pins every dependency; none needs an install script.
        [
            *_npm_cli(node),
            "install",
            str(tarball),
            "--no-audit",
            "--no-fund",
            "--omit=dev",
            "--ignore-scripts",
            *(["--silent"] if quiet else []),
        ],
        cwd=prefix,
        env=env,
        capture_output=quiet,
        text=True,
    )
    if result.returncode != 0 or not cli.exists():
        detail = (result.stderr or "").strip()[-2000:] if quiet else ""
        raise RuntimeNotReady(f"Installing the Artiwright JavaScript package failed (npm exit {result.returncode}). {detail}")
    return cli


def cli_path() -> str:
    """Path to the artiwright CLI (cli.js), installing the bundled package if needed."""
    explicit = os.environ.get("ARTIWRIGHT_CLI")
    if explicit:
        if not Path(explicit).exists():
            raise RuntimeNotReady(f"ARTIWRIGHT_CLI points at {explicit}, which does not exist.")
        return explicit
    return str(ensure_installed())


def main() -> None:
    """`artiwright-setup`: install ahead of time (useful when building a sandbox image)."""
    node = node_path()
    cli = cli_path() if os.environ.get("ARTIWRIGHT_CLI") else str(ensure_installed(quiet=False))
    version = subprocess.run([node, cli, "version"], capture_output=True, text=True, check=True).stdout.strip()
    print(f"Artiwright ready: {version}\nnode: {node}\ncli:  {cli}")


if __name__ == "__main__":
    main()
