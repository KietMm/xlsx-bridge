# Changelog

Versions follow [Semantic Versioning](https://semver.org). Before 1.0, a minor version may contain breaking changes.

## 0.1.0 - 2026-12-23

First release.

- `inspect`, `toUniver` and `fromUniver`, plus a Web Worker entry (`xlsx-bridge/worker`).
- Saving patches the original file: charts, pivots, macros, images, comments and other unedited parts are kept byte for byte.
- Limits and structured errors for untrusted files.

Saved files have not been opened in real Excel yet. They pass the Open XML SDK validator without new errors and open in LibreOffice.
