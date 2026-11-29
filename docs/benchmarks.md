# Benchmarks

Measured with `node scripts/bench-v01.mjs` after `pnpm build && pnpm engine:wasm` (M-series Mac).
Benchmark decks mix charts, tables and text cards, so they are heavier than the decks in ADR-002/007.
These numbers are from v0.1; rerun the script for current ones.

## v0.1 (2026-09-29)

| Measure | Inline (median / p90) | Worker pool (median / p90) |
|---|---|---|
| Export 10 slides (warm) | 67 ms / 76 ms | 67 ms / 79 ms |
| Export 20 slides (warm) | 83 ms / 89 ms | 85 ms / 127 ms |
| Export 100 slides (warm) | 335 ms / 354 ms | 330 ms / 343 ms |
| Longest event-loop stall, 100-slide export | 321 ms | 2 ms |

| Other | Result | Budget |
|---|---|---|
| Render one slide (1280×720 PNG), median / p90 | 27 ms / 29 ms | < 150 ms |
| Cold start to first file (new process, default pool) | 616 ms | — |

Node v24.21.0, darwin-arm64, 15 runs after warm-up.

The worker pool costs nothing measurable and keeps the event loop free: an inline 100-slide export
blocks it for ~0.3 s, the pool for ~2 ms. The performance budgets (warm 20-slide export under 500 ms, render under
150 ms per slide) are met.
