using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace PowerPointMailMerge
{
    /// <summary>
    /// Turns pictures embedded in a message into hidden attachments that the message refers to.
    /// Classic Outlook, Gmail and others do not show pictures embedded as data: addresses.
    /// Shared by the desktop add-in and the PDF service.
    /// </summary>
    internal sealed class InlineImages
    {
        private static readonly Regex Embedded = new Regex(
            "(?<start>\\ssrc\\s*=\\s*)(?<quote>[\"'])data:image/(?<type>png|jpe?g|gif);base64,(?<data>[A-Za-z0-9+/=\\s]+)\\k<quote>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private const string ContentId = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";
        private const string Hidden = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";

        public readonly string Html;
        /// <summary>Content IDs and the file that holds each picture.</summary>
        public readonly Dictionary<string, string> Files = new Dictionary<string, string>();

        public InlineImages(string html, string folder)
        {
            var known = new Dictionary<string, string>();
            Html = Embedded.Replace(html, delegate(Match match)
            {
                var data = match.Groups["data"].Value;
                string id;
                if (!known.TryGetValue(data, out id))
                {
                    byte[] bytes;
                    try { bytes = Convert.FromBase64String(data); }
                    catch (FormatException) { return match.Value; }
                    var name = "image" + (Files.Count + 1) + "." + match.Groups["type"].Value.ToLowerInvariant();
                    var file = Path.Combine(folder, name);
                    File.WriteAllBytes(file, bytes);
                    id = name + "@" + Guid.NewGuid().ToString("N");
                    known[data] = id;
                    Files[id] = file;
                }
                return match.Groups["start"].Value + "\"cid:" + id + "\"";
            });
        }

        public void AttachTo(Outlook.MailItem mail)
        {
            foreach (var picture in Files)
            {
                var attachment = mail.Attachments.Add(picture.Value, Outlook.OlAttachmentType.olByValue);
                attachment.PropertyAccessor.SetProperty(ContentId, picture.Key);
                attachment.PropertyAccessor.SetProperty(Hidden, true);
            }
        }
    }
}
