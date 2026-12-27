# Deployment

This page covers the older web version. For the installer, see [Releasing](RELEASING.md).

## Office add-in

1. Build the task pane on a development machine with Node.js LTS. For production, set `ADDIN_BASE_URL` to the final HTTPS host before `npm run build`.
2. Host the generated `dist/` files on that HTTPS origin and replace the sample developer/privacy/terms metadata with organization-owned URLs.
3. For Outlook delivery without Entra, install classic Outlook for Windows and sign the user into the desired mail profile. Entra registration is needed only when the organization chooses the optional Graph provider.
4. Configure centralized deployment or the organization's Office add-in catalog with `dist/manifest.json`. End users need PowerPoint and permission to use the add-in, not Node.js, npm, VS Code, or Visual Studio.

The manifest requests the delegated `Document.ReadWrite.User` Office permission so the task pane can read the active presentation through `getFileAsync`. After changing this permission, stop and restart the sideload session, close the old PowerPoint window, reopen the debugger-launched presentation, and approve the updated add-in permission if prompted. If the same permission error remains, remove the cached add-in registration and sideload the updated manifest again.

## Local PowerPoint PDF companion

The companion is Windows-only because it uses desktop PowerPoint for PDF rendering and classic Outlook COM for Entra-free email. Compile the C# files in `companion/PdfService` using `companion/Build-PdfService.ps1`, which invokes the .NET Framework compiler shipped with Windows. No Visual Studio or NuGet packages are required. Microsoft PowerPoint must be installed and activated, and classic Outlook must have the user's profile configured to send without Entra. If Windows Application Control is enforced, have IT sign or approve/allowlist the companion executable; do not bypass the policy.

Copy `settings.example.json` to the deployed companion's `settings.json` and replace the sample production origin with the exact task-pane origin. Run `Install-PdfService.ps1` elevated once per machine to create/trust the loopback TLS certificate, register the HTTPS URL, and create the **Mail Merge** desktop shortcut. The companion does not start at sign-in: the shortcut runs `Start-MailMerge.ps1`, which starts it on demand (and, in a development copy with `node_modules`, the add-in through `npm start`). It stops when its window is closed or after 15 minutes without requests; an open task pane calls `/health` every two minutes to keep it running. Review the generated certificate and installation policy with the organization's endpoint-security team before rollout. The add-in calls `https://localhost:49443/api/pdf`.

Logs are written to `%LOCALAPPDATA%\PowerPointMailMerge\logs`. Temporary PPTX/PDF files are removed when each request completes. The service does not run Office as a Windows service or in a server-side unattended Office session. Outlook uses `MailItem.Send()` through the selected profile account; Object Model Guard policy may require user/admin trust configuration.

## Optional Microsoft 365 Graph email

Classic Outlook is the default sending option. For Graph, register a single-page application in Microsoft Entra ID, add the deployed task-pane origin (locally, `https://localhost:3000`) as a redirect URI, and grant delegated `User.Read` and `Mail.Send`. Enter the application and tenant IDs in the add-in's Email step, select **Microsoft 365 Graph**, and use **Connect Microsoft 365**. No client secret is used; MSAL keeps its token cache in memory. Attachments up to 2.5 MB use `sendMail`; larger PDFs use a Graph attachment upload session.

## Release checks

- Run `npm run typecheck`, `npm test`, `npm run validate`, `npm run build`, and `npm audit --omit=dev`.
- On a clean Windows test machine, install the companion and verify its certificate/health endpoint from the deployed add-in origin.
- Use a multi-slide presentation with repeated and split-run placeholders. Compare the personalized PDF against a manually edited PowerPoint copy.
- Test classic Outlook account discovery and delivery to a designated test mailbox, optional Graph consent/upload sessions, duplicate warnings, and failed-only retry before enabling production sending.
- Keep the PowerPoint desktop app, Office.js manifest, HTTPS origin, Graph registration, and companion origin allowlist aligned across environments.