# Changelog

## 0.1.0 — 2026-12-13

Initial public build.

- GSTR-3B JSON assembly from the portal summary APIs.
- GSTR-1 offline ZIP/JSON download, plus generated Excel workbooks.
- GSTR-2B merged JSON, portal XLS, and generated Excel workbooks.
- Generated workbooks for GSTR-1, GSTR-2B and GSTR-3B, with custom ranges up
  to 24 months across financial years.
- Offline conversion for GSTR-1 (`.zip`/`.json`), GSTR-2B (`.json`/`.zip`) and
  GSTR-3B (`.json`).
- GSTR-3B workbook with Summary, 3.1, 3.2, e-commerce, inward supplies, ITC,
  tax paid, closing balances, declaration, liability breakup, reconciliation,
  data quality, source files and notes.
- GSTR-1 and GSTR-2B workbook detail sheets and reconciliation.
- Animated public demo site with GSTR-1 / GSTR-2B / GSTR-3B sample generation.
- Self-contained single-file demo build (`npm run build:demo`).
- Test suite and syntax checks.
