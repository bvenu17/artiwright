# ADR-007: Engine performance: interpreter, warm-up and a layout cache

- Status: accepted
- Date: 2026-09-28

## Context

The engine gate measured a warm 10-slide export at 48.7 ms median / 97.5 ms p90 (ADR-002). The next target was
p90 under 50 ms for 10 slides and under 500 ms for 100 slides. `scripts/profile-export.mjs`
shows the facade (build, toProto, encode) takes about 1 ms; the .NET engine is ~97% of the time.

Measured on an M-series Mac, Node 24, 10 slides:

| Build | Size (gzipped) | First export | Steady median / p90 |
|---|---|---|---|
| Interpreter (before) | 11.3 MB (3.5 MB) | 440 ms | 41 / 53 ms |
| Full AOT | 45 MB (10 MB) | 198 ms | 12 / 15 ms |
| Full AOT, `-Oz` | 46.6 MB (10 MB) | 193 ms | 18 / 20 ms |
| AOT, OpenXml schema assembly interpreted | — | hung at 100% CPU | — |
| Interpreter + layout cache + `warmUp()` (after) | 11.3 MB (3.5 MB) | 55 ms | 34 / 38 ms |

Of a one-slide export, the master and the 11 standard layouts were ~21 of ~28 ms.

## Decision

- Keep the interpreter build. Full AOT is 4× faster but 4× larger and breaks the 15 MB gate.
  Output is identical either way; AOT only changes speed.
- Cache layout XML in the engine, keyed by the layout's model bytes. Layouts with their own
  relationships (pictures, hyperlinks) are not cached. Cached output is byte-identical (tested).
- Give standard-layout and master placeholders stable creation ids (`stableCreationId`), as
  PowerPoint's own templates do, so the cache hits across decks.
- Add `warmUp()` to `@artiwright/presentation`: exports a representative deck a few times so
  the interpreter has optimized the hot paths and the standard layouts are cached. Long-running
  hosts (the MCP server and sandbox pool) call it at startup; one-shot scripts need not.
- Keep all 11 layouts in every deck. Dropping unused ones would save time but leave users unable
  to add slides from those layouts in PowerPoint.

## Consequences

- 10 slides: 34 / 38 ms (median / p90) steady; 100 slides: 182 / 191 ms. Both targets met.
- One major GC pause (~110–170 ms) still lands somewhere in the first ten exports of a process.
- `ARTIWRIGHT_WASM_PROPS` (build-wasm.mjs) and `ARTIWRIGHT_MONO_GC_PARAMS` (engine loader)
  stay available for experiments. Larger GC nurseries made no difference.
- Revisit an optional AOT engine package once deployment targets are known.

## Update (worker pool)

Engine calls now go through `getEngine()`, a one-worker `worker_threads` pool by default
(`ARTIWRIGHT_ENGINE=inline` restores in-thread calls). Export times are unchanged; the event loop
no longer stalls during exports. Results: [docs/benchmarks.md](../benchmarks.md).
