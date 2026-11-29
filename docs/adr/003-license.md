# ADR-003: License and dependency policy

- Status: accepted
- Date: 2026-09-28

## Decision

Apache-2.0 for all Artiwright code (includes a patent grant). Dependencies must be MIT,
BSD-2/3-Clause, ISC, Apache-2.0, 0BSD, OFL-1.1 (fonts) or file-level MPL-2.0.
GPL/AGPL/LGPL (bundled)/SSPL/proprietary are rejected in CI. A THIRD_PARTY_NOTICES.md is
generated for every release. See CLEAN_ROOM.md.
