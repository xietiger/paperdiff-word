# Vendored toword3 runtime

This directory contains the PaperDiff runtime subset of `toword3`:

- `packages/layout`
- `packages/shared`
- `packages/crossref`
- the production dependencies needed by those packages
- MathLive assets used by the formula editor

Development files, application builds, generated outputs, tests and the
upstream Git history are intentionally excluded.

PaperDiff uses this directory by default. `PAPERDIFF_TOWORD_ROOT` remains
available only as an explicit development override.
