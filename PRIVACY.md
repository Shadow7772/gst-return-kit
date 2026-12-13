# Privacy

GST Return Kit is local-first.

- **No account.** There is no sign-up, licence server or login manager.
- **No credentials.** The extension never asks for, reads or stores your GST
  username, password, OTP or session token.
- **No backend.** There is no server to upload data to.
- **No telemetry.** No analytics, crash uploads, remote configuration or
  tracking.
- **Local files only.** Portal JSON, PDFs and XLSX workbooks are written to
  your Chrome Downloads folder.
- **Minimal local state.** The extension stores only the last selected
  financial year and local file-status flags (such as ready, generating,
  expired, timestamps and portal messages). It does not store downloaded
  return contents in `chrome.storage`.
- **Portal requests.** Requests go only to the GST portal domains declared in
  `manifest.json`, using the session already present in your browser.
- **Demo.** The public demo page uses synthetic data and does not contact the
  GST portal. The single-file demo has all code and sample data embedded.

If you publish a fork, review `manifest.json` permissions and keep this file
accurate.
