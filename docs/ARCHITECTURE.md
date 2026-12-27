# Architecture

The installed add-in shows the same pane inside PowerPoint and answers its requests in-process, without a server; see [the desktop add-in design](DESKTOP-ADDIN-PLAN.md). The rest of this page describes the older web version, which shares the code in `src`.

```text
PowerPoint desktop
  Office.js task pane
    data import / field mapping / email editor / preview
    OOXML slide scanner and copy-based placeholder engine
      IPdfGenerationService -> local HTTPS companion -> PowerPoint COM -> PDF
      IEmailService -> Outlook COM (classic Outlook profile)
          or -> MSAL memory cache -> Microsoft Graph
```

## Boundaries

- `src/merge`: recipient types, spreadsheet import, placeholder engine, and row validation. It has no Office UI dependency.
- `src/powerpoint`: reads the active presentation through the Office.js compressed-file API and mutates only in-memory PPTX copies. It replaces text nodes rather than flattening paragraphs, retaining existing run-level formatting.
- `src/mail`: email rendering/sanitization, the `IEmailService` contract, Outlook and Graph implementations, concurrency runner, and template-scoped delivery ledger. Outlook sends through the user's local classic Outlook profile with no app password or Entra token; Graph remains optional. Generation and sending status are recorded separately so a failed PDF is retryable but a successfully sent recipient is never included in failed-only retry.
- `src/pdf`: `IPdfGenerationService` and the HTTP implementation. A different PDF provider can replace this module without changing UI or merge rules.
- `companion/PdfService`: loopback-only HTTPS listener. It receives one personalized PPTX, opens it read-only in desktop PowerPoint on an STA thread, exports PDF, and discards temporary files. Its `/api/outlook/accounts` and `/api/outlook/send` routes use classic Outlook COM on STA threads and never shut down the user's Outlook process.
- `src/taskpane`: Office.js host and presentation of the six workflow stages, including one unified field-source selector (Excel column, batch manual value, or global default), pausable PDF generation, and test email.

## Data and security

Imported workbooks are parsed in the browser using the vendor-maintained SheetJS distribution. For each field, a nonblank Excel cell overrides a per-batch fallback, which overrides the global Settings value. The same resolved recipient context feeds slide replacement, preview, email rendering, and PDF generation. HTML is sanitized with DOMPurify before preview/send and before being loaded from source mode into the visual editor. Entra IDs and the local PDF service URL are user/deployment configuration, never secrets. MSAL uses a memory-only cache; the Outlook path stores no token or password. A local delivery ledger stores template hash, recipient/email, status, timestamp, and failure text in browser local storage to protect against accidental resends.

The companion binds to `localhost`, rejects non-loopback clients, requires an exact configured `Origin`, applies request-size limits, runs PowerPoint with macro automation disabled, and deletes temporary files. Deploy only trusted HTTPS task-pane origins in its `settings.json`.

## Replacement behavior

Slide XML text paragraphs are scanned independently, and placeholders may span multiple `a:t` nodes/runs within a paragraph. A replacement is placed in the first run touched by that token; token characters in later runs are removed while surrounding text remains in its existing runs. This preserves the majority of template formatting but cannot represent a single replacement string in multiple styles. Unsupported/malformed braces are reported instead of silently rewritten.