# PowerPoint Mail Merge

Create a personalized PDF from a PowerPoint presentation for each person in an Excel or CSV list, then send it by email with classic Outlook. Your presentation is not changed.

**[Download for Windows](https://github.com/hassou/powerpoint-mail-merge/releases/latest/download/MailMergeSetup.exe)** · [User guide](docs/USER-GUIDE.md) · [Privacy](PRIVACY.md)

## What You Need

- Windows 10 or 11 with desktop PowerPoint.
- Classic Outlook for Windows, if you want to send emails. New Outlook and Outlook on the web are not supported.

It installs for your Windows account only, without administrator rights, and tells you when a new version is available. The installer is not signed yet, so Windows may warn you before opening it.

## For Developers

You need Windows, Node.js 24, and [Inno Setup 6](https://jrsoftware.org/isinfo.php). Visual Studio is not required.

```powershell
npm ci
.\desktop\Restore-BuildFiles.ps1
npm test
.\installer\Build-Installer.ps1
```

The installer is written to `release`. To try a build without installing it, close PowerPoint and run `.\desktop\Build-DesktopAddIn.ps1`, then `.\desktop\Register-DesktopAddIn.ps1`.

- [Making a release](docs/RELEASING.md)
- [Desktop add-in design](docs/DESKTOP-ADDIN-PLAN.md) and [architecture](docs/ARCHITECTURE.md)
- [Older web version](docs/WEB-VERSION-GUIDE.md) and [its deployment](docs/DEPLOYMENT.md)
