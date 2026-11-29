# ADR-005: Units, indexes and ids

- Status: accepted
- Date: 2026-09-28

## Decision

- API units are CSS pixels at 96 DPI. Storage uses OOXML units: EMU for lengths
  (1 px = 9525 EMU), hundredths of a point for font sizes, 1/1000 percent for percentages,
  1/60000 degree for angles.
- All indexes in the API are 0-based.
- Every object has a permanent `creation_id` (UUID). Agent-facing output uses anchors:
  a 2-letter kind prefix (`sl`, `sh`, `ch`, `tb`, `im`, `nt`, `th`, `ws`, `rg`), an underscore,
  and 8 Crockford base32 characters derived deterministically from the creation id.
