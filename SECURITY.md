# Security policy

## Supported versions

The latest `0.1.x` release is supported with security fixes.

## Reporting a vulnerability

Please use GitHub's **private vulnerability reporting** on this repository
(Security → Advisories → New draft security advisory). Do not open a public
issue for a security problem.

Please include:

- The affected version.
- Steps to reproduce, using synthetic data.
- The expected and actual result.
- Whether the issue involves credential exposure, data exfiltration, or
  arbitrary code execution.

Do **not** include real GSTINs, client returns, credentials or downloaded
portal files in a report.

## Scope

In scope:

- The Chrome extension (`background.js`, `popup.js`, `lib/`).
- The static demo (`index.html`, `assets/`, `demo/`).
- Local file handling and XLSX generation.
- Any path that could send GST data to a third party.

Out of scope:

- The GST portal itself or GSTN infrastructure.
- Portal terms-of-use questions.
- Workbook totals being wrong because the source JSON was incomplete;
  please report those as a data-quality issue, not a security issue.
- Social engineering or physical access.

## What the extension does not do

It does not store credentials, send telemetry, use a backend, or upload GST
data. It writes files to the user's Downloads folder. The demo uses synthetic
data only.
