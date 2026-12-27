# Desktop Add-in Plan

Status, December 27, 2026: steps 1 to 3 are built. A real email received from inside PowerPoint, 32-bit Office, and a trial on another PC are still to be checked. The installer is not signed.

## Prototype results

Build with `desktop\Build-DesktopAddIn.ps1`, add to PowerPoint with `desktop\Register-DesktopAddIn.ps1`, and remove with `desktop\Register-DesktopAddIn.ps1 -Remove`. The build needs the WebView2 SDK 1.0.4402.50 files in `desktop\lib`, which are not in git.

| Check | Result |
| --- | --- |
| Button, pane, and scan inside PowerPoint | Works; unsaved edits are included |
| PDF export inside PowerPoint | Works on a two-slide file: about 2.6 seconds for the first, about 0.3 seconds each after |
| No server or open port; PowerPoint closes normally | Confirmed |
| 50 MB upload from the pane to C# | Arrives intact in a test window, so chunking is not needed |
| Saving a batch | Browser downloads lost files without an error (10 of 12 saved). The add-in now writes them itself: 60 of 60 in a test window |
| Final build inside PowerPoint, 12 PDFs from a real presentation | Confirmed by the user: all saved, freeze acceptable |
| 32-bit Office | **Not tested yet** |

## Step 2 results

| Check | Result |
| --- | --- |
| 50 PDFs, with pause, resume, and cancel | Works in a test window |
| Test email, 50-person send, one failure, retry of only the failure, duplicate warning | Works in a test window with a fake mailbox |
| PDF exports overlapping while two recipients are processed at once | Prevented; requests take turns |
| Real classic Outlook: accounts, chosen sender, attachment | Works with two accounts; messages were built and discarded, not sent |
| Pause, resume, and cancel while sending, then **Send only unsent** | Works in a test window: 50 people reached, no repeats |
| Sent history after scanning unchanged slides again | Was lost, risking duplicate emails. Fixed; the history now follows the slide content |
| Real email sent from inside PowerPoint | **Not tested yet** |
| Accented names from UTF-8 CSV files | Fixed, with a test; this also applies to the web version |
| Project tests | 17 of 17 pass. The two earlier failures were mistakes in the tests |

Outlook must already be open. Otherwise it could close again with messages still in its Outbox, so the add-in asks the user to open it.

## Goal

Let someone install Mail Merge from one setup file and use it from PowerPoint, with no server, Node.js, Microsoft 365 app upload, or administrator rights.

**In scope for version 1:** the current workflow (import, fields, preview, PDFs, test email, send, history) on Windows with desktop PowerPoint and classic Outlook.

**Out of scope for version 1:** Mac, PowerPoint on the web, new Outlook, and sending through Microsoft 365 Graph. Graph needs its own sign-in design and is already optional.

## Design

```text
PowerPoint
  Mail Merge add-in (C#, .NET Framework 4.8, loaded by PowerPoint)
    Home > Mail Merge button
    Side pane containing WebView2
      The existing pane: HTML, CSS, TypeScript, shipped as local files
        | internal requests, no network port
    C# host
      Read the open presentation  -> PowerPoint
      Export PDF                  -> PowerPoint
      List accounts, send email   -> classic Outlook
```

### Main choices

| Choice | Decision | Why |
| --- | --- | --- |
| Add-in type | Plain COM add-in, not VSTO | No VSTO runtime for users and no Visual Studio needed to build. It takes more setup code than VSTO. |
| Pane | WebView2 showing the existing pages | Keeps the interface and merge code instead of rewriting them in C#. |
| Pages | Local files under a private `https://` name inside WebView2 | Nothing to host. Browser features that need a secure page should keep working. |
| Pane to C# | WebView2 intercepts the current `/api/pdf` and `/api/outlook/*` requests | The TypeScript clients stay almost unchanged. Tested with 50 MB. |
| Merge logic | Stays in TypeScript | It already works on an in-memory copy and has tests. |
| Installer | Per-user, no administrator rights | Files go in `%LOCALAPPDATA%\Programs`, with registration under the current user. |

### How one PDF is made

1. C# saves a temporary copy of the open presentation with `SaveCopyAs`, including unsaved edits. The original is not changed.
2. The pane fills in one recipient's fields, as it does now.
3. C# opens that copy read-only without a window, exports the PDF, and deletes the temporary files.

## What gets reused

| Part | Size | Result |
| --- | --- | --- |
| `src/merge` (fields, import, validation) | 162 lines | Reuse as is |
| `src/mail` batches, history, template | 133 lines | Reuse as is |
| `src/mail/outlookEmailService.ts`, `src/pdf/pdfService.ts` | 103 lines | Reuse with a new internal address |
| `src/powerpoint/presentationService.ts` | 220 lines | Reuse scanning and replacement; replace `readOpenPresentation` and its two Office.js helpers |
| `src/taskpane` HTML and CSS | 275 lines | Reuse; remove the service address and Graph settings |
| `src/taskpane/taskpane.ts` | 1,183 lines | Mostly reuse; change startup, remove the keep-alive and Graph paths |
| `companion/PdfService/Program.cs` | 608 lines | Reuse the PDF export and Outlook code; remove the HTTPS server, origin checks, and idle timer |
| `tests/merge.test.ts` | 197 lines | Keep |

**Not needed:** `manifest.json`, the dev server, the certificate and port setup, the Mail Merge shortcut and launcher, `src/mail/emailService.ts` except its shared types, and the unused Word, Excel, Outlook, and command template files.

**New work:** the add-in host, ribbon button, pane, request handler, installer and uninstaller, and update check.

## Risks

| Risk | Effect | Plan |
| --- | --- | --- |
| PDF export runs on PowerPoint's main thread | PowerPoint freezes briefly for each PDF | Export one at a time and return control between recipients so Pause and Cancel work. Measure in the prototype. |
| Add-in code runs inside PowerPoint | A crash could close PowerPoint, and PowerPoint may disable slow or crashing add-ins | Catch and log every error at the boundary; load WebView2 only when the pane is opened. |
| Export changes PowerPoint's macro security setting | It would affect the user's own session | Restore the previous value after every export. |
| Sent history is stored inside the current add-in | It will not carry over, so **duplicate warnings will not know about earlier sends** | Tell existing users, or add an export/import step before moving. |
| Unsigned installer | Windows may warn, and some workplaces will block it | Sign the installer and add-in before wide sharing. |
| 32-bit and 64-bit Office | The add-in may not appear | Register for both and test both. |
| Missing WebView2 | The pane cannot open | The installer checks for it and installs Microsoft's runtime if needed. |
| Outlook security policy | Sending may prompt or be blocked | Same limit as today; report it clearly. |

## Steps

Each step ends with something to check before continuing. The current version stays untouched until step 4.

1. **Prototype.** Button, existing pane, read the open presentation, create one PDF. No email.
   - *Passes if:* it works with no server or open port, unsaved edits appear in the PDF, a 50 MB presentation works, and PowerPoint closes normally.
2. **Full workflow.** Outlook accounts, test email, batches with pause and cancel, saved settings, and history. Resolve the two failing tests.
   - *Passes if:* a 50-recipient PDF batch finishes, and emails reach a test mailbox.
3. **Installer.** Per-user install, upgrade, and uninstall.
   - *Passes if:* a standard user on a clean PC can install, use, upgrade, and remove it, with both 32-bit and 64-bit Office.
4. **Release.** Neutral default email, privacy notice, signing, new user guide, and a trial with one or two people.

**Stop after step 1 if** the freezes are unacceptable or large presentations cannot be passed reliably. The alternative is a small helper program that the add-in starts and stops itself.

## Tools needed

This PC has 64-bit Microsoft 365 Apps, WebView2, and .NET Framework 4.8 or later. It does not have Visual Studio or the .NET SDK, and they are not required for the prototype: the C# compiler included with Windows already builds the current helper.

- **Step 1:** Microsoft's WebView2 SDK package.
- **Step 3:** an installer builder. Inno Setup is the suggested choice; it was not found in its usual location.

## Decisions made

1. **Signing:** not yet. See [Releasing](RELEASING.md).
2. **Default email:** a neutral one.
3. **Graph sending:** only in the web version.
4. **Updates:** the pane reads the latest version from GitHub Releases and installs it when the user clicks **Update**. Each version has its own folder, so updating never replaces files in use.
