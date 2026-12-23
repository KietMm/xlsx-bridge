# Changelog

Versions follow [Semantic Versioning](https://semver.org). Before 1.0, a minor version may contain breaking changes.

## 0.1.1 - 2026-12-23

- Fixed: `LET` / `LAMBDA` parameter names were also prefixed outside their own call, e.g. `LET(x,1,x)+SUM(x)`, which gives `#NAME?` in Excel.
- Fixed: typing in a cell saved Univer's default text colour (`#1B1C1F`) as a fixed font colour.

## 0.1.0 - 2026-12-23

First release.

- `inspect`, `toUniver` and `fromUniver`, plus a Web Worker entry (`xlsx-bridge/worker`).
- Saving patches the original file: charts, pivots, macros, images, comments and other unedited parts are kept byte for byte.
- Limits and structured errors for untrusted files.

Saved files have not been opened in real Excel yet. They pass the Open XML SDK validator without new errors and open in LibreOffice.
