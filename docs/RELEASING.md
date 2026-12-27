# Making a Release

GitHub builds and publishes the installer when a version tag is pushed.

1. Set the new version, for example `npm version 1.1.0 --no-git-tag-version`.
2. Commit the change to `main` and wait for the **Checks** workflow to pass.
3. Push a matching tag: `git tag v1.1.0`, then `git push origin v1.1.0`.
4. The **Release** workflow tests, builds, and publishes `MailMergeSetup.exe` and `latest.json`.
5. Edit the release notes on GitHub so they tell users what changed.

Installed copies read `latest.json` from the newest release that is not a draft or pre-release. They install a newer version only when the user clicks **Update**, and only if the installer matches the SHA-256 hash in that file. The hash catches damaged or mismatched downloads. It does not protect against someone who can publish releases in this repository, so protect the GitHub account with two-factor authentication.

**To withdraw a bad release,** delete it on GitHub so the previous one becomes the latest again. People who already updated stay on the bad version until you publish a higher one, so follow up with a fix.

## Check before tagging

- Install over the previous version, open the pane, make a PDF, and send yourself a test email.
- Uninstall, and check that the button is gone from PowerPoint.
- Test with 32-bit Office when the C# code or registration changed.

## Signing

The installer is not signed, so Windows SmartScreen may warn people and some workplaces will block it. A code-signing certificate or service fixes this. Sign `PowerPointMailMerge.Desktop.dll` before the installer is compiled, and `MailMergeSetup.exe` before its hash is written to `latest.json`.
