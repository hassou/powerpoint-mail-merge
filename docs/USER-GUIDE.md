# User Guide

[Back to the README](../README.md)

This guide helps you turn a PowerPoint presentation into personalized PDFs and email them using classic Outlook on a Windows PC.

**Try your first run with one or two rows containing your own email address. Use the full list only after checking the test.**

## 1. Check What You Need

- Windows 10 or 11 with desktop PowerPoint, installed and activated.
- **Classic Outlook for Windows**, signed into your sending account. New Outlook and the browser version do not work. You only need Outlook for sending, not for making PDFs.
- A PowerPoint presentation and an Excel or CSV list of people.

## 2. Install

1. Download **MailMergeSetup.exe** from the [latest release](https://github.com/hassou/powerpoint-mail-merge/releases/latest).
2. Open it and follow the steps. No administrator rights are needed.
3. Open PowerPoint and choose **Home > Mail Merge**. If PowerPoint was already open, close and reopen it first.

Windows may say that it protected your PC, because the installer is not signed with a paid certificate yet. Continue only if you downloaded it from the link above. On a work PC, ask IT first.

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

Matching the field names to your column names makes the next step easier. The default email uses `First_name`, `Workshop_name`, and `Sender_name`; you can supply these values or edit the message.

## 4. Import Your List and Match the Fields

1. With your prepared presentation open, open **Home > Mail Merge**.
2. On **Data**, click **Choose a list** and pick your Excel or CSV file, or drop the file onto that box.
3. Check the number of people and the sample rows. Only the first four rows and columns are shown in the sample, not the whole list.
4. Click **Scan open presentation**. The **Fields** step opens by itself.
5. Fields that match a column name are already filled in. Fields marked **Needs a value** are not: choose a column, or keep **Same for everyone** and type the value.
6. Check **Column with email addresses**.
7. Open **Settings** to save details you reuse, such as your own name. Click **Save**.

Fields under **Only in your email** are needed for sending, not for making PDFs. If you correct your list and choose it again, the values you typed are kept.

If a person's cell is empty, the saved detail from **Settings** is used when there is one. Check the preview whenever you use shared values.

## 5. Prepare Your Email

1. Open **Email** and enter your **Subject**. You can use fields here too, for example `Your {{Workshop_name}} certificate`.
2. Keep **Visual** selected and edit the message as you would a normal email. Leave any fields you want personalized inside double braces.
3. If you add or change fields in the subject or message, return to **Fields** and check their sources.
4. Open classic Outlook, click **Find Outlook accounts**, then choose the correct **Account**.

Your subject and message are remembered for next time. **Use the default message** brings back the original one, and **Undo** reverses that. You do not need to enter an email password.

## 6. Preview and Send a Test

1. Open **Preview** and choose a person.
2. Check the personalized slide text and email. Make sure the names, dates, subject, and shared details are correct.
3. Click **Show the PDF** to see the actual PDF layout. Check every page for text that does not fit or fields that have not been replaced.
4. Return to **Email**, enter your own address under **Try it on yourself**, and click **Send test email with PDF**.
5. Open the received email and its PDF attachment. A test sends only to the address you entered, not to the whole list.

Do not proceed to the full batch until the test looks correct.

## 7. Generate the PDFs and Send

1. When your test is correct, import your real recipient list on **Data**. Check the field mappings again and preview a few recipients.
2. Open **PDFs**. You can skip this step if you only want to send. PowerPoint may pause briefly for each PDF.
3. Click **Create PDFs** (the button shows how many) and wait for the results. The files go to your Downloads folder. This step does not send email.
4. Use **Pause**, **Resume**, or **Cancel remaining** if needed. These controls take effect between recipients.
5. Resolve any generation failures before sending.
6. Open **Send**. Anything still missing is listed there with a **Fix** button. People with a wrong address or a missing value are skipped.
7. Click **Review send**. Read the confirmation carefully, then click the send button, which shows how many emails will go out, only when you are ready. Sending is a real email action and cannot be undone by this tool.
8. Use **Pause**, **Resume**, or **Cancel remaining** if needed. Emails already being sent, usually one or two, still go out. Changes you make while paused do not affect that batch.
9. After cancelling, click **Review send** and choose **Send only unsent** to continue with the people who are left. Do this before editing the slides: an edited presentation counts as a new one, with no sent history. If several people share one email address, check them yourself, because the history is kept per address.
10. Keep the add-in open until sending finishes and inspect the results. To retry failures, click **Review send** again and choose **Send only unsent** or **Send only failed**, whichever is offered.

Previously sent warnings rely on history saved on this device. Do not assume another computer will know what you have already sent. If a result is unclear, check Outlook before retrying.

## 8. Update or Remove

**Update:** when a new version is out, a message appears at the top of the Mail Merge pane. Click **Update**, then close and reopen PowerPoint when you are ready. You can also open **Settings** and click **Check for updates**.

**Remove:** close PowerPoint, open Windows **Settings > Apps > Installed apps**, find **PowerPoint Mail Merge**, and choose **Uninstall**. You are asked whether to delete your saved details, message, and sent history too.

## Common Problems

| What you see | What to do |
| --- | --- |
| **Mail Merge** is missing in PowerPoint | Close and reopen PowerPoint. Open it normally, not with **Run as administrator**. If it is still missing, open **File > Options > Add-ins**, choose **Disabled Items** or **COM Add-ins** next to **Manage**, and turn on **PowerPoint Mail Merge**. |
| The pane says it could not open | Install Microsoft Edge WebView2 Runtime from [Microsoft](https://developer.microsoft.com/microsoft-edge/webview2/#download), then reopen PowerPoint. |
| No Outlook accounts appear | Open classic Outlook, check that your account can send a normal email, then click **Find Outlook accounts** again. |
| A field is blank or still shows braces | Check its spelling and its source in **Fields**, then preview again. |
| Outlook warns about or blocks sending | Follow your organization's Outlook security policy and ask IT for help. |
| A send failed or the test email is missing | Check the address, your connection, Outlook's Outbox and Sent Items, and the recipient's junk folder before retrying. |
| An update could not be installed | Click **Download page** and install the new version yourself. |

If you need more help, [report the problem](https://github.com/hassou/powerpoint-mail-merge/issues). Issues are public, so leave out names, email addresses, and other personal details.
