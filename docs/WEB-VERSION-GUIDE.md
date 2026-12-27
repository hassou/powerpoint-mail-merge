# Web Version Guide

**Most people should use the [installer](USER-GUIDE.md) instead.** This guide is for the older Office web add-in, which needs Node.js and a local helper.

[Back to the README](../README.md)

This guide helps you turn a PowerPoint presentation into personalized PDFs and email them using classic Outlook on a Windows PC. No coding is needed. First-time setup does require a few commands and permission to install a local helper.

**Try your first run with one or two rows containing your own email address. Use the full recipient list only after checking the test.**

## 1. Check What You Need

- Desktop PowerPoint for Windows, installed and activated.
- **Classic Outlook for Windows**, already signed into your sending account. Open it and check that you can send a normal email. New Outlook and the browser version are not suitable for this guide.
- Your PowerPoint presentation and an Excel or CSV recipient list.
- An internet connection for setup and sending email.

If your IT team has already installed the add-in and its PDF/email helper, open PowerPoint and look for **Home > Mail Merge**. Skip to step 3. You do not need the setup commands below.

## 2. Set Up a Downloaded Copy Once

If the add-in has not been installed for you, follow these steps. On a work PC, ask IT for approval before installing software or accepting certificate prompts.

### Install the Prerequisite

1. Download and install the **LTS** version of Node.js from [nodejs.org](https://nodejs.org/). Keep the default installation choices.
2. Find the solution folder in File Explorer, then open **officejs > PowerPoint Mail Merge Tool**. This is the folder containing the README and the companion folder.
3. Copy that folder's full path from the File Explorer address bar.
4. Open **Windows PowerShell** from the Start menu.
5. Type the following, replacing the example path with the path you copied. Keep the quotation marks, then press Enter:

```powershell
cd "C:\Your folder\officejs\PowerPoint Mail Merge Tool"
```

6. Run this command and wait until it finishes:

```powershell
npm install
```

### Prepare the PDF and Email Helper

This helper lets the add-in create PDFs using PowerPoint and send email using Outlook.

1. In the same PowerShell window, run:

```powershell
.\companion\Build-PdfService.ps1
```

2. Wait for a message starting with **Built**. Leave the generated settings unchanged for this local setup.
3. Open a second **Windows PowerShell** window by right-clicking it in the Start menu and choosing **Run as administrator**. Approve the Windows prompt only if you are authorized to do so.
4. Run the same `cd` command from above to open the project folder in this new window.
5. Run:

```powershell
.\companion\Install-PdfService.ps1
```

6. Wait for **Installed the local PDF service**. You can then close the administrator window. A **Mail Merge** shortcut is now on your desktop. The helper runs only when you use that shortcut, not when you sign into Windows.

Use your usual Windows account for this installation. If Windows asks for a different administrator's account, stop and ask IT to install the helper for your usual account.

If scripts are blocked or permission is denied, ask IT for help. Do not disable your computer's security settings. You only need to install this helper once; do not rerun its installer each time you use the tool.

### Open the Add-in

1. Close any PowerShell windows left from the setup.
2. Double-click **Mail Merge** on your desktop. It starts the PDF/email helper and the add-in.
3. Accept the local development certificate or Office permission prompts only for this trusted copy of the solution and with your organization's approval.
4. Wait for PowerPoint to open, then choose **Home > Mail Merge**.
5. Leave the minimized PDF service window and the add-in's web server window open while you work. Closing the PDF service window stops everything.

## 3. Prepare Your Presentation and Recipient List

1. Open your presentation in desktop PowerPoint. Save a backup before preparing it.
2. Wherever you want personalized text, type a field name inside double braces, such as `{{First_name}}` or `{{Workshop_name}}`. Use normal editable slide text, not text inside a picture.
3. In Excel, put column names in the first row and one person in each following row. Give every column a different name. For example:

| First_name | Email | Workshop_name |
| --- | --- | --- |
| Alex | your-address@example.com | Introduction to Excel |
| Sam | your-address@example.com | Introduction to Excel |

4. Replace the example address with your own real email address for the first test.
5. Put the recipient list on the **first worksheet** and save it as an Excel file or CSV. The file must be no larger than 15 MB.

Matching the field names to your column names makes the next step easier. The supplied email message also uses `First_name`, `Workshop_name`, and `Sender_name`; you can supply these values or edit the message.

## 4. Import Your List and Match the Fields

1. With your prepared presentation open, open **Home > Mail Merge**.
2. On **Data**, click **Choose a list** and pick your Excel or CSV file, or drop the file onto that box.
3. Check the number of people and the sample rows. Only the first four rows and columns are shown in the sample, not the whole list.
4. Click **Scan open presentation**. The **Fields** step opens by itself.
5. Fields that match a column name are already filled in. Fields marked **Needs a value** are not: choose a column, or keep **Same for everyone** and type the value.
6. Check **Column with email addresses**.
7. Open **Settings** to save details you reuse, such as your name, phone number, and other details. Click **Save**.

Fields under **Only in your email** are needed for sending, not for making PDFs. If you correct your list and choose it again, the values you typed are kept.

If a person's cell is empty, the saved detail from **Settings** is used when there is one. Check the preview whenever you use shared values.

## 5. Prepare Your Email

1. Open **Email** and enter your **Subject**. You can use fields here too, for example `Your {{Workshop_name}} certificate`.
2. Keep **Visual** selected and edit the message as you would a normal email. Leave any fields you want personalized inside double braces.
3. If you add or change fields in the subject or message, return to **Fields** and check their sources.
4. If you see **Send through**, keep **Connected classic Outlook** selected.
5. Open classic Outlook, click **Find Outlook accounts**, then choose the correct **Account**.

You do not need to enter an email password into the add-in. Use **Microsoft 365 Graph** only if your IT team has configured that alternative for you.

## 6. Preview and Send a Test

1. Open **Preview** and choose a person.
2. Check the personalized slide text and email. Make sure the names, dates, subject, and shared details are correct.
3. Click **Show the PDF** to see the actual PDF layout. Check every page for text that does not fit or fields that have not been replaced.
4. Return to **Email**, enter your own address under **Try it on yourself**, and click **Send test email with PDF**.
5. Open the received email and its PDF attachment. A test sends only to the address you entered, not to the whole list.

If previewing or testing reports that the helper is unavailable, see the troubleshooting table below. Do not proceed to the full batch until the test looks correct.

## 7. Generate the PDFs and Send

1. When your test is correct, import your real recipient list on **Data**. Check the field mappings again and preview a few recipients.
2. Open **PDFs**. You can skip this step if you only want to send. If you see it, leave **PowerPoint PDF service URL** as `https://localhost:49443`.
3. Click **Create PDFs** (the button shows how many) and wait for the results. The files go to your Downloads folder. This step does not send email.
4. Use **Pause**, **Resume**, or **Cancel remaining** if needed. These controls take effect between recipients.
5. Resolve any generation failures before sending.
6. Open **Send**. Anything still missing is listed there with a **Fix** button. People with a wrong address or a missing value are skipped.
7. Click **Review send**. Read the confirmation carefully, then click the send button, which shows how many emails will go out, only when you are ready. Sending is a real email action and cannot be undone by this tool.
8. Use **Pause**, **Resume**, or **Cancel remaining** if needed. Emails already being sent, usually one or two, still go out. Changes you make while paused do not affect that batch.
9. After cancelling, click **Review send** and choose **Send only unsent** to continue with the people who are left. Do this before editing the slides: an edited presentation counts as a new one, with no sent history. If several people share one email address, check them yourself, because the history is kept per address.
10. Keep the add-in open until sending finishes and inspect the results. To retry failures, click **Review send** again and choose **Send only unsent** or **Send only failed**, whichever is offered.

Previously sent warnings rely on history saved on this device. Do not assume another computer will know what you have already sent. If a result is unclear, check Outlook before retrying.

## 8. Open It Again Later

**IT-installed version:** double-click **Mail Merge** on your desktop to start the helper, then open PowerPoint, your presentation, and **Home > Mail Merge**.

**Downloaded local version:** double-click **Mail Merge** on your desktop, then open your presentation and **Home > Mail Merge**. You do not need to repeat the installation steps. When finished, close the PDF service window from the taskbar. If you forget, everything stops by itself about 15 minutes after the Mail Merge pane is closed.

Import your list and scan the presentation again for a new session. Check the sender, settings, and preview before each batch.

## Common Problems

| What you see | What to do |
| --- | --- |
| `npm` is not recognized | Install Node.js LTS, then close and reopen PowerShell. |
| A command cannot find the project files | Repeat the `cd` step using the folder that contains the README and companion folder. |
| Windows blocks a script, application, or certificate | Stop and ask IT to approve the installation. Do not bypass the warning. |
| Mail Merge is missing in PowerPoint | For a downloaded copy, start it with the **Mail Merge** desktop shortcut and use the PowerPoint window it opens. For an IT-installed copy, ask IT to check the installation. |
| The Mail Merge window says your Microsoft 365 sign-in expired | Open PowerShell in the project folder, run `npm run signin`, and sign in with your Microsoft 365 account. Then double-click **Mail Merge** again. |
| PowerPoint says the presentation cannot be read | Save the file, close the old PowerPoint window, restart the add-in, and open the presentation in the newly launched window. Approve the add-in permission if prompted and authorized. |
| The PDF helper cannot be reached | Check that its one-time installation succeeded and the URL is `https://localhost:49443`. Double-click **Mail Merge** on your desktop to start the helper. If it still fails, ask IT; do not repeatedly rerun the installer. |
| No Outlook accounts appear | Open classic Outlook and check that your account can send a normal email, then try **Find Outlook accounts** again. |
| A field is blank or still shows braces | Check its spelling and its source in **Fields**, then preview again. |
| Outlook warns about or blocks sending | Follow your organization's Outlook security policy and ask IT for help. |
| A send failed or the test email is missing | Check the address, your connection, Outlook's Outbox and Sent Items, and the recipient's junk folder before retrying. |

For installation support, share the exact error message with your IT team. The [deployment guide](DEPLOYMENT.md) has the technical details they may need.