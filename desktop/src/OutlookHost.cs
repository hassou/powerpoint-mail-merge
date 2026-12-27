using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Mail;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace PowerPointMailMerge.Desktop
{
    public sealed class MailAccount
    {
        public string email { get; set; }
        public string displayName { get; set; }
    }

    public sealed class MailRequest
    {
        public string Account;
        public string Recipient;
        public string Subject;
        public string HtmlBody;
        public string AttachmentName;
        public byte[] Attachment;

        public void Validate()
        {
            if (String.IsNullOrWhiteSpace(Account)) throw new InvalidDataException("Choose the Outlook account to send from.");
            if (String.IsNullOrWhiteSpace(Subject)) throw new InvalidDataException("Enter an email subject.");
            if (Subject.Length > 998) throw new InvalidDataException("The email subject is too long.");
            if (String.IsNullOrWhiteSpace(HtmlBody)) throw new InvalidDataException("Enter an email message.");
            // MailAddress also accepts names and lists; only a single plain address is wanted here.
            try { if (new MailAddress(Recipient).Address != Recipient) throw new FormatException(); }
            catch (Exception) { throw new InvalidDataException("Enter a valid recipient email address."); }
            if (Attachment.Length < 5 || System.Text.Encoding.ASCII.GetString(Attachment, 0, 5) != "%PDF-" ||
                !AttachmentName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The personalized PDF is missing or not valid.");
        }
    }

    /// <summary>What the pane needs from the mail program. Runs away from PowerPoint's main thread.</summary>
    public interface IMailHost
    {
        Task<List<MailAccount>> GetAccounts();
        Task Send(MailRequest request);
    }

    public sealed class OutlookHost : IMailHost
    {
        private static readonly object OneAtATime = new object();

        public Task<List<MailAccount>> GetAccounts()
        {
            return Run(delegate(Outlook.Application outlook)
            {
                var result = new List<MailAccount>();
                foreach (Outlook.Account account in outlook.Session.Accounts)
                {
                    var address = account.SmtpAddress;
                    if (!String.IsNullOrEmpty(address)) result.Add(new MailAccount { email = address, displayName = account.DisplayName ?? address });
                }
                if (result.Count == 0) throw new InvalidOperationException("No signed-in accounts were found in classic Outlook.");
                return result;
            });
        }

        public Task Send(MailRequest request)
        {
            return Run(delegate(Outlook.Application outlook)
            {
                WithMessage(outlook, request, delegate(Outlook.MailItem mail) { ((Outlook._MailItem)mail).Send(); });
                return true;
            });
        }

        /// <summary>Builds the message exactly as it would be sent, then discards it. For checks only.</summary>
        internal Task<string> Rehearse(MailRequest request)
        {
            return Run(delegate(Outlook.Application outlook)
            {
                string summary = null;
                WithMessage(outlook, request, delegate(Outlook.MailItem mail)
                {
                    summary = "attachments=" + mail.Attachments.Count + " name=" + mail.Attachments[1].FileName + " size=" + mail.Attachments[1].Size +
                        " to=" + mail.To + " subject=" + mail.Subject + " html=" + mail.HTMLBody.Length + " accountMatches=" + (mail.SendUsingAccount.SmtpAddress == request.Account);
                    ((Outlook._MailItem)mail).Close(Outlook.OlInspectorClose.olDiscard);
                });
                return summary;
            });
        }

        private static void WithMessage(Outlook.Application outlook, MailRequest request, Action<Outlook.MailItem> finish)
        {
            request.Validate();
            Outlook.Account sender = null;
            foreach (Outlook.Account account in outlook.Session.Accounts)
                if (String.Equals(account.SmtpAddress, request.Account, StringComparison.OrdinalIgnoreCase)) sender = account;
            if (sender == null) throw new InvalidOperationException("The account " + request.Account + " is no longer available in Outlook.");

            var folder = Path.Combine(Path.GetTempPath(), "PptMailMerge", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                var file = Path.Combine(folder, SafeName.For(request.AttachmentName) + ".pdf");
                File.WriteAllBytes(file, request.Attachment);
                var mail = (Outlook.MailItem)outlook.CreateItem(Outlook.OlItemType.olMailItem);
                mail.SendUsingAccount = sender;
                var chosen = mail.SendUsingAccount;
                if (chosen == null || !String.Equals(chosen.SmtpAddress, sender.SmtpAddress, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Outlook did not accept the chosen sender account, so nothing was sent.");
                mail.To = request.Recipient;
                mail.Subject = request.Subject;
                mail.BodyFormat = Outlook.OlBodyFormat.olFormatHTML;
                var images = new InlineImages(request.HtmlBody, folder);
                mail.HTMLBody = images.Html;
                mail.Attachments.Add(file, Outlook.OlAttachmentType.olByValue);
                images.AttachTo(mail);
                finish(mail);
            }
            finally
            {
                try { Directory.Delete(folder, true); }
                catch (Exception error) { Log.Write(error); }
            }
        }

        // Outlook may take a while to answer, so it gets its own thread and PowerPoint stays usable.
        private static Task<T> Run<T>(Func<Outlook.Application, T> work)
        {
            var completion = new TaskCompletionSource<T>();
            var thread = new Thread(new ThreadStart(delegate
            {
                try
                {
                    lock (OneAtATime) completion.SetResult(WithOutlook(work));
                }
                catch (COMException error)
                {
                    Log.Write(error);
                    completion.SetException(new InvalidOperationException("Outlook could not finish this request: " + error.Message));
                }
                catch (Exception error) { completion.SetException(error); }
            }));
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
            return completion.Task;
        }

        private static T WithOutlook<T>(Func<Outlook.Application, T> work)
        {
            var type = Type.GetTypeFromProgID("Outlook.Application", false);
            if (type == null) throw new InvalidOperationException("Classic Outlook is not installed. New Outlook does not support this add-in.");
            // Started from here, Outlook could close again with the messages still in its Outbox.
            if (Process.GetProcessesByName("OUTLOOK").Length == 0) throw new InvalidOperationException("Open classic Outlook, then try again.");
            var outlook = (Outlook.Application)Activator.CreateInstance(type);
            try { return work(outlook); }
            finally { Marshal.ReleaseComObject(outlook); }
        }
    }

    internal static class SafeName
    {
        /// <summary>A file name without its extension or any character Windows does not allow.</summary>
        public static string For(string requested)
        {
            foreach (var character in Path.GetInvalidFileNameChars()) requested = requested.Replace(character, '_');
            return Path.GetFileNameWithoutExtension(requested);
        }
    }
}
