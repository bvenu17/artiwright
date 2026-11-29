# Contributing

Artiwright is created and maintained by Venugopal Balaji.

**Issues are welcome:** bug reports (with the file that went wrong, if you can share it), feature
requests and questions all help.

Please follow the [code of conduct](CODE_OF_CONDUCT.md). Report security problems privately, as
[SECURITY.md](SECURITY.md) describes.

**Pull requests are not accepted.** To keep the design consistent, all code is written by the
maintainer. If you have found a fix, describe it in an issue instead. You are free to fork the
project under the Apache License 2.0.

## Building it yourself

You need Node 24 LTS with pnpm 9, the .NET 10 SDK with the wasm-tools workload, and Python 3.11+
with uv. Then:

```bash
pnpm install && pnpm build && pnpm engine:wasm && pnpm test
```

[docs/development.md](docs/development.md) covers the repository layout, packaging, the Python
package, containers and how releases are made.

## Dependency policy

Allowed licenses: MIT, BSD-2-Clause, BSD-3-Clause, ISC, Apache-2.0, 0BSD, OFL-1.1 (fonts),
MPL-2.0 (file-level, isolated). GPL, AGPL, LGPL (bundled), SSPL and proprietary licenses are blocked by CI.

## Engine code runs in WebAssembly

`Artiwright.Engine` is compiled to `browser-wasm`. Some .NET APIs throw there even though
native tests pass, notably most of `System.Security.Cryptography` (MD5, AES, …), threads and
file system access. The TypeScript end-to-end tests run the real WASM build: run `pnpm verify`
before pushing engine changes.
