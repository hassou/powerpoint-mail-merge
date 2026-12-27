using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace PowerPointMailMerge.Desktop
{
    /// <summary>Reads the multipart/form-data that the pane's own FormData requests produce.</summary>
    internal sealed class MultipartForm
    {
        private sealed class Part
        {
            public string FileName;
            public byte[] Content;
        }

        private static readonly Regex NamePattern = new Regex("[ ;]name=\"([^\"]*)\"");
        private static readonly Regex FileNamePattern = new Regex("[ ;]filename=\"([^\"]*)\"");
        private readonly Dictionary<string, Part> parts = new Dictionary<string, Part>(StringComparer.Ordinal);

        public string Text(string name) { return Encoding.UTF8.GetString(Find(name).Content); }
        public byte[] Bytes(string name) { return Find(name).Content; }
        public string FileName(string name) { return Find(name).FileName ?? ""; }

        private Part Find(string name)
        {
            Part part;
            if (!parts.TryGetValue(name, out part)) throw new InvalidDataException("The request is missing its " + name + ".");
            return part;
        }

        public static MultipartForm Read(byte[] body)
        {
            var form = new MultipartForm();
            var position = IndexOf(body, Encoding.ASCII.GetBytes("\r\n"), 0);
            if (position <= 0) throw Incomplete();
            var delimiter = Encoding.ASCII.GetBytes("\r\n" + Encoding.ASCII.GetString(body, 0, position));
            var headerEnd = Encoding.ASCII.GetBytes("\r\n\r\n");
            while (true)
            {
                position += 2;
                var contentStart = IndexOf(body, headerEnd, position);
                if (contentStart < 0) throw Incomplete();
                var headers = Encoding.UTF8.GetString(body, position, contentStart - position);
                contentStart += headerEnd.Length;
                var contentEnd = IndexOf(body, delimiter, contentStart);
                if (contentEnd < 0) throw Incomplete();

                var content = new byte[contentEnd - contentStart];
                Buffer.BlockCopy(body, contentStart, content, 0, content.Length);
                var fileName = FileNamePattern.Match(headers);
                form.parts[NamePattern.Match(headers).Groups[1].Value] = new Part { FileName = fileName.Success ? fileName.Groups[1].Value : null, Content = content };

                position = contentEnd + delimiter.Length;
                if (position + 2 > body.Length) throw Incomplete();
                if (body[position] == '-' && body[position + 1] == '-') return form;
            }
        }

        private static InvalidDataException Incomplete()
        {
            return new InvalidDataException("The data arrived incomplete. Try again.");
        }

        private static int IndexOf(byte[] source, byte[] pattern, int start)
        {
            for (var index = start; index <= source.Length - pattern.Length; index++)
            {
                var offset = 0;
                while (offset < pattern.Length && source[index + offset] == pattern[offset]) offset++;
                if (offset == pattern.Length) return index;
            }
            return -1;
        }
    }
}
