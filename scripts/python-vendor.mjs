// Copies the artiwright tarball into the Python package, so the wheel carries it, and the license
// and notice beside pyproject.toml.
// Run after `pnpm pack:local`: pnpm python:vendor
import { copyFileSync, readFileSync, readdirSync, rmSync } from "node:fs";

const pack = new URL("../out/pack/", import.meta.url);
const vendor = new URL("../python/src/artiwright/_vendor/", import.meta.url);
// The current version's tarball: out/pack keeps the ones packed before it.
const { version } = JSON.parse(
  readFileSync(new URL("../packages/artiwright/package.json", import.meta.url), "utf8"),
);
const tgz = readdirSync(pack).find((f) => f === `artiwright-${version}.tgz`);
if (!tgz) throw new Error(`No artiwright-${version}.tgz in out/pack: run pnpm pack:local first.`);
for (const old of readdirSync(vendor).filter((f) => f.endsWith(".tgz"))) rmSync(new URL(old, vendor));
copyFileSync(new URL(tgz, pack), new URL(tgz, vendor));
// The wheel and sdist carry the license and notice (pyproject's license-files reads them here).
for (const f of ["LICENSE", "NOTICE"])
  copyFileSync(new URL(`../${f}`, import.meta.url), new URL(`../python/${f}`, import.meta.url));
console.log(`python/src/artiwright/_vendor/${tgz}`);
