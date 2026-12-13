# GST Return Kit

An independent, unofficial Chrome extension for downloading Indian GST portal data. It is not affiliated with, endorsed by, or supported by GSTN or any government body. It uses the GST portal's own endpoints and the user's existing browser session. It does not file returns or provide tax advice.

**What it is not:** there is no account system, no license server, no paywall, no telemetry, no credential storage, and no backend. The GST portal login is still required because the data lives behind your authenticated GST session.

## Supported in v0.1

| Return | Portal status | JSON | PDF | Excel |
|---|---|---|---|---|
| GSTR-3B | Filing status | Yes (built from portal summary APIs) | Best-effort portal trigger | Yes (generated workbook from the portal JSON; FY or custom range up to 24 months) |
| GSTR-1 | Filing status | Yes (portal offline ZIP) | Best-effort portal trigger | Yes (generated workbook from the offline JSON; FY or custom range up to 24 months) |
| GSTR-2B | Availability (Available / Not generated) | Yes (all chunks merged) | No (portal page offers JSON/Excel) | Yes (portal XLSX + generated workbook) |
| GSTR-9 | Annual status | Not yet | Three system PDFs | Table 8A and Table 12 ZIPs |

GSTR-9 is annual. The **Returns / Annual Returns** navigation separates monthly returns from annual work. The Annual Returns section has its own financial year and five system-generated downloads: the system-computed GSTR-9 summary, the GSTR-1/1A/IFF annual summary, and the GSTR-3B annual summary as PDFs, plus the Table 8A document details and Table 12 GSTR-1/1A HSN details as ZIPs. GSTR-9C is not available until GSTR-9 is filed; the portal locks it.

Downloads are saved under `Downloads/<GSTIN>/<FY>/<RETURN>/`. A GSTR-1 Excel range that crosses financial years is saved under `Downloads/<GSTIN>/<startFY>_to_<endFY>/GSTR1/`; GSTR-2B and GSTR-3B ranges use `.../GSTR2B/` and `.../GSTR3B/` the same way.

Periods can be selected as a full financial year or as a custom From/To month range (up to 24 months). A custom range may cross financial years; each period is filed under its own FY.

## Demo site

The repository root contains a static, dependency-free landing page at `index.html`. It explains the workflow through a seven-step animated scroll story, an architecture map and the reconciliation checks, and includes a live sample workbook generator with a GSTR-1 / GSTR-2B / GSTR-3B switch: the page imports the same `lib/gstr1.js`, `lib/gstr2b.js`, `lib/gstr3b.js` and `lib/xlsx.js` used by the extension, builds the selected workbook from synthetic data, and downloads the real `.xlsx`.

Run it locally by double-clicking `start-demo.bat`, or:

```powershell
cd <extension-folder>
python -m http.server 8080
```

Then open `http://localhost:8080`. Do not open `index.html` directly: browsers block ES modules and the demo `fetch` on `file://`. To publish it, enable GitHub Pages from the repository root (`main` / `/`). Replace the placeholder `github.com/your-username/...` links in `index.html` with the real repository URL.

The demo never contacts the GST portal and uses a synthetic GSTIN. It is not part of the extension ZIP.

### Single-file demo

To share the demo as one self-contained HTML file:

```powershell
npm run build:demo
```

This writes `dist/gst-return-kit-demo.html`. It contains the HTML, CSS, all library modules and the three sample JSON files inline, so it runs offline by opening the file directly — no server required.

Use it for email, WhatsApp, a USB stick or a quick local review. For a LinkedIn post, host the file and share the URL instead: LinkedIn cannot preview an attached HTML file. The same file works on GitHub Pages, Netlify Drop or any static host. Rerun `npm run build:demo` after changing the site.

## Install

1. Open Chrome or Edge.
2. Go to `chrome://extensions`.
3. Enable **Developer mode**.
4. Click **Load unpacked** and choose the extracted extension folder.
5. Pin **GST Return Kit** from the extensions menu.

No build step, no `npm install`, and no external libraries are required.

## Use

1. Log in at `https://services.gst.gov.in/services/login` and land on the services dashboard.
2. Open the extension popup.
3. If it asks for the Return Dashboard, click **Open Return Dashboard**. The extension opens the services dashboard and clicks the portal's own **Return Dashboard** link (GSTN rejects many direct jumps to the return URL).
4. Choose **FY** for a full financial year, or **Custom** for a From/To range; then choose the return tab.
5. Use:
   - **Gen** - asks the GST portal to generate the offline file for one period.
   - **Generate all** (GSTR-1) - queues every filed period for the financial year, skips files that are already generated or generating, and shows live progress.
   - **JSON** - downloads the portal's offline ZIP (or the merged GSTR-2B JSON / assembled GSTR-3B JSON).
   - **Download all** - downloads every filed period for the active return, one at a time, with progress and a Stop button. For GSTR-2B, periods marked **Not generated** are skipped.
   - **XLS** (GSTR-1) - builds one Excel workbook for that period from the portal's offline JSON. **Excel all** builds one workbook from every period currently shown; in **Custom** mode, **Excel range** builds it from the full range, up to 24 months. The workbook keeps the sample GSTR-1 layout and adds every other section present in the JSON, plus reconciliation checks and a source-file sheet.
   - **Convert files** (GSTR-1) - choose one or more already-downloaded GSTR-1 `.zip` or `.json` files and build the same workbook entirely offline. It works from the connect panel too, so no GST login or portal request is needed. It uses only the files you explicitly select, merges their periods (up to 24 months), flags unreadable or mismatched files, and saves under the same folder rules.
   - **FY / Custom switch** - **FY** shows one financial year from the Financial year dropdown. **Custom** replaces it with a From month/year and To month/year range. The custom table shows the entire range, even when it crosses financial years, with a summary such as `Apr 2025 – Oct 2026 · 19 periods · 2025-26 / 2026-27`. **Generate range** (GSTR-1) and **Download range** act on the same range, up to 24 months. The chosen mode is remembered.
   - **Returns / Annual Returns** - the top switch separates the monthly returns workspace (GSTR-3B, GSTR-1, GSTR-2B) from the annual workspace. The top-right open action opens the portal page for the active section.
   - **GSTR-9** - in Annual Returns, choose the financial year and download all five portal-generated system documents: the system summary PDF, GSTR-1/1A/IFF annual summary PDF, GSTR-3B annual summary PDF, Table 8A document details ZIP, and Table 12 HSN details ZIP. Table 8A and Table 12 can take up to 20 minutes to generate; the row shows **Pending** until the portal finishes. GSTR-9C and the filed-return documents are separate work.
   - **PDF** - selects the period on the Return Dashboard, opens the portal's own filed-return view, and saves the PDF bytes generated by the portal.
   - **XLS** (GSTR-2B) - opens the portal's GSTR-2B download page through the Return Dashboard, clicks the portal's Excel control, and saves the generated bytes.
   - **Excel** (GSTR-2B) - builds a detailed workbook from the GSTR-2B JSON. **Excel all** and **Excel range** build one workbook across periods, up to 24 months. **Convert GSTR-2B** converts already-downloaded GSTR-2B `.json`/`.zip` files offline. The workbook includes ITC Available/Not Available/Rejected summaries, B2B/B2BA, CDNR/CDNRA, ISD/ISDA, IMPG/IMPGSEZ, ECOM/ECOMA, rejected/pending documents, supplier summary, HSN, Data Quality and Source Files.
    - **Excel** (GSTR-3B) - builds a detailed workbook from the portal GSTR-3B JSON. **Excel all** and **Excel range** build one workbook across periods, up to 24 months. **Convert GSTR-3B** converts already-downloaded GSTR-3B `.json` files offline. The workbook includes Summary, 3.1 Outward Supplies, 3.2 Inter-State Supplies, E-Commerce, Inward Supplies, Table 4 ITC with section subtotals, Tax Paid with cash/ITC/NLS utilisation, Closing Balances, Declaration flags, Liability Breakup, internal Reconciliation, Data Quality & Checks, Source Files and Notes. Every table sheet ends with a SHEET NOTES block explaining its columns, totals and caveats.

Generated-file progress is saved locally per GSTIN, financial year, return, and period. Closing the popup, restarting Chrome, or clicking Refresh no longer forgets that a file is generating. While the popup is open, generating periods are rechecked about once a minute.

PDF downloads activate the portal page, select the requested period, click the portal's own PDF control, and capture the file bytes that the portal generates. GSTR-2B JSON and XLS open the portal's 2B page through the Return Dashboard. The first JSON download leaves that tab open for later downloads. If the portal does not produce bytes, the page stays open with an on-page message instead of claiming success.

## How it works

- `background.js` is the only place that talks to the GST portal.
- Opening the return dashboard uses a **services handoff**: it opens/reuses `services.gst.gov.in`, finds the portal's own "Return Dashboard" control, clicks it, and verifies the return tab. If GSTN returns Access Denied, it navigates back to `services/auth/fowelcome`, retries the handoff once, and only then reports failure.
- Generated ZIPs are **fetched with the portal session**, not handed to Chrome's download manager as a portal URL. The extension rejects HTML/login/expired pages, verifies the ZIP magic bytes, and saves only validated bytes. This prevents saving an Access Denied page as a `.zip`.
- File state is stored in `chrome.storage.local` per `GSTIN | FY | return | period`. Only status flags, timestamps, and portal messages are stored; no file contents or credentials. The popup restores that state on open and polls generating periods.
- **Generate all** (GSTR-1) queues one portal request at a time, skips periods already ready or recently requested, and persists every period's result so the queue can be resumed safely.
- **Custom range** derives each period's financial year from its `MMYYYY`, so a range can cross 1 April. The table shows every month in the range (19 months = 19 rows), and each row's file state/download is keyed by its own period-derived FY. Files are stored under the correct FY folder and their status is persisted per period.
- PDF and GSTR-2B Excel are **captured from the portal's own page code**. The extension selects the period through the Return Dashboard's Angular controls, opens the filed-return page, and hooks the portal's `pdfMake`/blob generation. It saves only validated `%PDF` or XLSX (`PK`) bytes. This is the same mechanism the portal uses when you click Download yourself.
- GSTR-1 PDF is generated from the **GSTR-1 summary page** (`VIEW SUMMARY` → `DOWNLOAD (PDF)`), GSTR-3B PDF from the filed tile's **DOWNLOAD**, and GSTR-2B Excel from `/gstr2b/auth/gstr2bdwld` → **GENERATE EXCEL FILE TO DOWNLOAD**.
- All portal requests are executed **inside the GST page** with `chrome.scripting.executeScript({ world: "MAIN" })`. That means the requests use the page's cookies, origin, referrer, and Angular `at` token naturally. The extension never reads or stores credentials.
- Filing status comes from `/returns/auth/api/rolestatus?rtn_prd=MMYYYY`.
- GSTR-1 JSON comes from `/returns/auth/api/offline/download/generate` with `flag=0` (check) or `flag=1` (generate).
- GSTR-1 Excel is built locally from the JSON inside that offline ZIP. `lib/gstr1.js` normalizes every GSTR-1 section (B2B, B2CL, B2CS, CDNR, CDNUR, exports, advances, TXP, HSN, documents, nil, e-commerce, imports, amendments and unknown future sections), merges periods across financial years, and adds a Summary, Data Quality & Checks, Source Files and Notes sheet. `lib/xlsx.js` writes a real XLSX without an external library; `lib/zip.js` reads the portal ZIP and writes the XLSX ZIP. No data leaves the browser.
- **Convert files** uses the same pipeline on user-selected local files. The file picker grants access only to the chosen files; the extension cannot read the Downloads folder on its own and does not request any new permission.
- GSTR-2B Excel is built locally from the downloaded GSTR-2B JSON. `lib/gstr2b.js` handles both the current invoice-level JSON and the older R2A item-level shape, all `docdata` sections, `docdataRej`, `itcsumm` and `cpsumm`, and reconciles portal ITC totals against computed detail totals. It uses the same `lib/xlsx.js` writer.
- GSTR-3B JSON is assembled from the filed summary (`/gstr3b/summary`), a `getgenpdf` fallback, the nil-return form details, and `/gstr3b/taxpayble`.
- GSTR-3B Excel is built locally from that JSON. `lib/gstr3b.js` reads `sup_details`, `inter_sup`, `eco_dtls`, `inward_sup`, `itc_elg`, `intr_ltfee`, `taxpayble`, `tt_val`, `qn` and `liab_breakup`. It uses the declared interest and late fee, keeps a negative liability as filed, and tracks cross-utilisation of IGST/CGST/SGST credit and NLS set-off. It adds internal arithmetic checks, a Data Quality sheet, Source Files and Notes.
- GSTR-2B JSON comes from `/gstr2b/auth/api/gstr2b/getjson`, including the chunk loop (`fn=1..fc`) and a merge by GSTIN.
- GSTR-2B has **no filing status**. The popup probes the same `getjson` endpoint once per due period and labels the period **Available** when the portal returns 2B data, or **Not generated** when it returns no data. The probe uses an open GSTR-2B tab; already-downloaded periods are marked Available from saved state, and other periods show **Open 2B** until the first 2B download opens the page. The column refreshes automatically after that. Direct 2B URLs are still never opened.
- PDFs are not fabricated. The extension calls the portal's Angular function (`downloadGSTR3Bpdf`, GSTR-1 generators) or clicks the portal's own download button, and Chrome saves the portal output.
- `lib/portal.js` contains only pure parsing/formatting helpers and is unit-tested with `node:test`.

## Permissions

| Permission | Why |
|---|---|
| `scripting` | Run the portal API functions in the GST page context. |
| `downloads` | Save portal ZIP/JSON/PDF/XLSX files and monitor interrupted downloads. |
| `storage` | Remember the last selected financial year and local generation/file-status flags. |
| Host access to `return`, `gstr2b`, `services`, `files` | Read the authenticated portal session and download generated files. |

No `cookies`, `webNavigation`, `identity`, `declarativeNetRequest`, or `tabs` permission is requested.

## File layout

```
GSTReturnKit/
  manifest.json
  background.js        service worker, portal calls, download orchestration
  popup.html           popup markup
  popup.css            popup styles
  popup.js             popup state and UI
  icons/               original extension icons
  index.html           static demo/landing page (not part of the extension ZIP)
  start-demo.bat       local static server for the demo page
  scripts/             build-single-demo.mjs (self-contained HTML builder)
  assets/              site CSS, site JS and social preview image
  demo/                synthetic GSTR-1, GSTR-2B and GSTR-3B samples for the live demo
  dist/                generated single-file demo (not part of the extension ZIP)
  lib/portal.js        pure portal parsers/formatting helpers
  lib/gstr1.js         pure GSTR-1 JSON normalizer, merger, checks and workbook model
  lib/gstr2b.js        pure GSTR-2B normalizer, ITC reconciliation and workbook model
  lib/gstr3b.js        pure GSTR-3B normalizer, payment reconciliation and workbook model
  lib/xlsx.js          dependency-free XLSX writer
  lib/zip.js           ZIP reader/writer used by the GSTR-1 and GSTR-3B Excel exports
  tests/portal.test.mjs
  tests/gstr1.test.mjs
  tests/gstr2b.test.mjs
  tests/gstr3b.test.mjs
  tests/xlsx.test.mjs
  tests/zip.test.mjs
  package.json         test scripts only (no dependencies)
  README.md
```

## Verify locally

```powershell
cd <extension-folder>
npm test
npm run check
```

`npm test` runs the parser, ZIP, XLSX and GSTR-1/GSTR-2B/GSTR-3B workbook tests with Node's built-in test runner. `npm run check` syntax-checks the JavaScript files. Both require Node 20+; Node 25 is installed here. The tests use synthetic return data only; no client workbook or GST data is stored in the repository.

## Access Denied recovery

If the popup shows **GST portal access denied**:

1. Click **Repair portal session**. The extension navigates to the services dashboard, clicks the portal's Return Dashboard link, and verifies the result.
2. If it still fails, log out of GST, clear cookies/site data for `gst.gov.in`, log in again at `https://services.gst.gov.in/services/login`, then reopen the extension and click **Repair portal session**.
3. If the portal's own Return Dashboard link also shows Access Denied, the issue is the GST session/account/IP, not the extension.

The extension retries the handoff once per request. It does not loop or hammer the portal.

## Known limitations / next steps

- **GSTR-1 PDF requires the summary page.** The extension opens GSTR-1 → **VIEW SUMMARY** → **DOWNLOAD (PDF)**. If GSTN changes those labels, the portal page stays open with a message showing the controls that were found.
- **GSTR-9C is locked until GSTR-9 is filed.** The portal does not expose GSTR-9C documents before GSTR-9 filing. The Annual Returns section downloads the three system-generated PDFs and the Table 8A / Table 12 ZIPs; GSTR-9C and the filed-return documents are next.
- **Table 8A and Table 12 need portal generation time.** The portal can take up to 20 minutes to compile these ZIPs. The extension shows **Pending** and allows a retry; it does not fake the file or bypass the portal's generation queue.
- **GSTR-2B Excel uses the download page.** The extension goes through the Return Dashboard's GSTR-2B **DOWNLOAD** link, then clicks **GENERATE EXCEL FILE TO DOWNLOAD**. GSTR-2B offers JSON and Excel there; there is no GSTR-2B PDF button on that page. If the page cannot run, it stays open with a message.
- **PDF/XLS generation uses the portal.** PDF activates the portal page so the portal's `pdfMake` builder runs; XLS opens the 2B page through the Return Dashboard. If the portal needs manual help, the page stays open with a message. The finished file appears in Chrome Downloads.
- **The first GSTR-2B download opens the portal 2B page.** The availability column shows **Open 2B** until a 2B tab exists, then fills in automatically after the download.
- **Generation still takes GSTN time.** Generate all only sends the requests; the portal usually takes 5-20 minutes to compile each file. Progress is saved, but the file is not available sooner.
- **Download all runs while the popup is open.** Closing the popup stops the remaining queue; files already saved stay saved. Generate all continues in the background.
- **Custom range downloads JSON/offline ZIP, not PDF.** PDF is a per-period portal operation. GSTR-1, GSTR-2B and GSTR-3B offer **Excel range** for the generated workbook; the portal-generated GSTR-2B XLS remains per-period. A range is limited to 24 months.
- **GSTR-3B and GSTR-2B have no separate generation step.** Their JSON is assembled/fetched at download time, so only GSTR-1 has Generate all.
- **Portal file links expire.** A file that has not been rechecked for about five days is shown as Expired instead of Ready, because GSTN's generated links are time-limited.
- **GSTR-1 Excel is generated, not portal-native.** It is built from the portal's offline JSON. The workbook follows the sample GSTR-1 layout and covers every section found in the JSON; unknown future sections are preserved in **Other Data**. A period with no generated offline JSON is shown as **Not available** in the workbook Summary and listed in **Data Quality & Checks**; run **Gen** or **Generate all** first. The export is limited to 24 months. **Convert files** reads only the ZIP/JSON files you explicitly choose; it cannot scan the Downloads folder.
- **GSTR-2B Excel is generated from JSON.** It supports the current invoice-level JSON and the older R2A item-level shape. Sections not present in a period (ISD, imports, e-commerce, rejected) remain available as empty summary/reporting sheets; detail sheets appear when records exist. **Convert GSTR-2B** reads only the files you choose. The export is limited to 24 months.
- **GSTR-3B Excel is generated from JSON.** It is a summary return with no invoice-level data. Tax Paid derives the tax component from each ledger debit less the declared interest and late fee, so the columns add up exactly; the portal's rupee rounding can still create paise differences. A negative liability is kept as filed and shown as an NLS set-off in the month it is used. **Convert GSTR-3B** reads only the `.json` files you choose. The export is limited to 24 months. Reconciliation is internal to GSTR-3B; matching 3.1 with GSTR-1 or 4(C) with GSTR-2B needs those returns and is outside this workbook.
- **No consolidated annual workbooks, ledger, Notice Radar, or login manager yet.** Those are separate features, not part of the first MVP.
- **No sandbox.** GSTN has no test environment. The portal integration is written against the current endpoint shapes and must be exercised with a real GST account.
- **Portal changes will break selectors.** The diagnostics panel and per-step error messages are there to make that obvious quickly.

## Privacy

- No analytics, telemetry, remote config, or bug-report upload.
- No passwords, GST credentials, or tokens are stored by the extension.
- Only the last selected financial year and local file-status flags (generating/ready/expired, timestamps, portal messages) are stored locally. No downloaded file contents are stored.
- All downloaded data stays in Chrome's Downloads folder.

## Disclaimer

This is an unofficial personal project. It is not affiliated with, endorsed by, or supported by GSTN or any government body. It does not file returns and does not provide tax advice. Use it at your own risk, verify every figure against the portal, and comply with GSTN's terms of use. **Convert** features read only the files you explicitly select.

## License

MIT. See [LICENSE](LICENSE).
