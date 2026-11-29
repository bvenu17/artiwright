# Clean-room policy

Artiwright is an independent implementation, built from public specifications and tested against
real Office applications. No third-party proprietary code, documentation, schemas or other
material may enter this repository.

## Allowed

- Public specifications: ECMA-376 / ISO/IEC 29500 (Office Open XML) and the public Open XML SDK
  documentation.
- Open-source libraries used under their own licenses (see the allow-list in
  [ADR-003](docs/adr/003-license.md) and [CONTRIBUTING.md](CONTRIBUTING.md)).
- Observing the files Office applications write, for interoperability testing.
- Measurements taken for compatibility, recorded as numbers: for example the advance widths and
  line metrics of fonts Office uses (`packages/fonts/src/metrics-data.ts`), so text breaks where
  Office breaks it. The font files themselves are never committed.
- General architectural ideas (for example "a code-execution tool over a document SDK").

## Not allowed

- Copying, translating or paraphrasing source code from proprietary packages, in any form,
  including minified or decompiled.
- Copying proprietary documentation, prompt or skill text, examples or schemas.
- Committing proprietary files, or content extracted from them other than the measurements above.

When in doubt, work from the public specification and test against real Office apps.
