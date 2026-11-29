# ADR-002: OOXML engine

- Status: accepted (gate passed 2026-09-28)
- Date: 2026-09-28

## Context

We need high-fidelity, schema-complete .pptx/.xlsx writing (and reading later) that installs
as a normal npm dependency.

## Decision

Write the translator ("Artiwright.Engine") in C# on Microsoft's Open XML SDK (MIT), target
.NET 10 LTS, and compile it to WebAssembly (`browser-wasm`, trimmed, invariant globalization).
TypeScript talks to it through `[JSExport]` methods that take and return protobuf bytes.
The same library also builds as a native console app for debugging and server use.

## Gate

Engine package <= 15 MB, cold start <= 1.5 s, warm 10-slide export <= 100 ms, OpenXmlValidator clean.
If the gate fails: ADR-002b, a TypeScript writer on the same protobuf schema.

## Results (2026-09-28)

Measured with `node scripts/bench-engine.mjs` on an Apple Silicon Mac (darwin-arm64), Node v24.21.0,
.NET SDK 10.0.401, Open XML SDK 3.5.1, trimmed `browser-wasm` publish, no AOT.

| Metric | Gate | Result |
|---|---|---|
| Engine size (uncompressed `_framework`) | <= 15 MB | **11.06 MB** (35 files; DocumentFormat.OpenXml is 5.6 MB) |
| Cold start (import + boot runtime) | <= 1.5 s | **171 ms median, 232 ms max** |
| First export (10 slides, 60 shapes) | n/a | 340 ms (interpreter warm-up) |
| Warm export, 10 slides | <= 100 ms | **48.7 ms median, 97.5 ms p90** |
| OpenXmlValidator | 0 errors | **0 errors** |

On the GitHub ubuntu-latest runner (2 vCPU): cold start 206 ms median, warm export 63.8 ms median / 102 ms p90
(just over the p90 line on a shared CI machine; see ADR-007 for the follow-up).

Trimming produced no IL warnings. The runtime boots unmodified under Node via `dotnet.create()`;
`byte[]` crosses the boundary as `Uint8Array` in both directions.

**Decision: go.** Keep the .NET WASM engine. Follow-ups:

- Warm p90 is close to the gate. Before larger decks, profile facade → proto encoding versus engine
  time, and evaluate WASM AOT (`RunAOTCompilation`) and jiterpreter settings for throughput.
- Run engine calls off the main thread (worker_threads), in a worker pool for the MCP server.
- Files are checked by hand in PowerPoint, Keynote, LibreOffice and Google Slides.
