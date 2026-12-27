using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace PowerPointMailMerge.Desktop
{
    /// <summary>
    /// Looks for a newer release on GitHub and installs it when the user asks. Setup puts each
    /// version in its own folder, so it can run while PowerPoint is open. The new version is used
    /// the next time PowerPoint starts.
    /// </summary>
    public sealed class Updates
    {
        private const string SetupName = "MailMergeSetup.exe";
        private const long LargestSetup = 200L * 1024 * 1024;
        private static readonly SemaphoreSlim OneAtATime = new SemaphoreSlim(1, 1);
        private static Version installed;

        private readonly Uri releases;
        private readonly Version current;

        public Updates() : this(new Uri(BuildInfo.Releases), new Version(BuildInfo.Version)) { }

        internal Updates(Uri releasesAddress, Version currentVersion)
        {
            releases = releasesAddress;
            current = currentVersion;
        }

        private sealed class Release
        {
            public Version Version;
            public string Hash;
        }

        public async Task<Dictionary<string, object>> Check()
        {
            var latest = await ReadLatest();
            var state = "none";
            if (latest.Version > current) state = installed != null && installed >= latest.Version ? "restart" : "available";
            return new Dictionary<string, object> { { "state", state }, { "current", current.ToString() }, { "version", latest.Version.ToString() } };
        }

        public async Task Install()
        {
            if (!await OneAtATime.WaitAsync(0)) throw new InvalidOperationException("An update is already being installed.");
            string folder = null;
            try
            {
                var latest = await ReadLatest();
                if (latest.Version <= current) throw new InvalidOperationException("Mail Merge is already up to date.");
                folder = Path.Combine(Path.GetTempPath(), "PowerPointMailMerge-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(folder);
                var setup = Path.Combine(folder, SetupName);
                await Download(new Uri(releases, "download/v" + latest.Version + "/" + SetupName), setup);
                if (!String.Equals(Hash(setup), latest.Hash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("The downloaded update did not match the published release, so it was not installed.");

                var code = await Task.Run(delegate
                {
                    using (var process = Process.Start(new ProcessStartInfo(setup, "/VERYSILENT /SUPPRESSMSGBOXES /NORESTART") { UseShellExecute = false }))
                    {
                        process.WaitForExit();
                        return process.ExitCode;
                    }
                });
                if (code != 0) throw new InvalidOperationException("The update could not be installed (code " + code + ").");
                installed = latest.Version;
            }
            finally
            {
                OneAtATime.Release();
                try { if (folder != null) Directory.Delete(folder, true); }
                catch (Exception error) { Log.Write(error); }
            }
        }

        /// <summary>Opens the release page in the user's own browser.</summary>
        public void ShowNotes()
        {
            Process.Start(new ProcessStartInfo(new Uri(releases, "latest").AbsoluteUri) { UseShellExecute = true });
        }

        private async Task<Release> ReadLatest()
        {
            string text;
            using (var client = Client(TimeSpan.FromSeconds(20)))
            {
                client.MaxResponseContentBufferSize = 64 * 1024;
                text = await client.GetStringAsync(new Uri(releases, "latest/download/latest.json"));
            }
            var values = new JavaScriptSerializer().DeserializeObject(text) as Dictionary<string, object>;
            object version = null, hash = null;
            if (values != null)
            {
                values.TryGetValue("version", out version);
                values.TryGetValue("sha256", out hash);
            }
            if (!Regex.IsMatch(version as string ?? "", @"^\d{1,5}\.\d{1,5}\.\d{1,5}$") || !Regex.IsMatch(hash as string ?? "", "^[0-9a-fA-F]{64}$"))
                throw new InvalidDataException("The update information could not be read.");
            return new Release { Version = new Version((string)version), Hash = (string)hash };
        }

        private static async Task Download(Uri address, string file)
        {
            using (var client = Client(TimeSpan.FromMinutes(10)))
            using (var response = await client.GetAsync(address, HttpCompletionOption.ResponseHeadersRead))
            {
                response.EnsureSuccessStatusCode();
                using (var source = await response.Content.ReadAsStreamAsync())
                using (var target = new FileStream(file, FileMode.CreateNew))
                {
                    var buffer = new byte[81920];
                    int count;
                    while ((count = await source.ReadAsync(buffer, 0, buffer.Length)) > 0)
                    {
                        if (target.Length + count > LargestSetup) throw new InvalidDataException("The update is larger than expected, so it was not installed.");
                        await target.WriteAsync(buffer, 0, count);
                    }
                }
            }
        }

        private static HttpClient Client(TimeSpan timeout)
        {
            // Inside PowerPoint, .NET would otherwise pick outdated security protocols.
            var client = new HttpClient(new HttpClientHandler { SslProtocols = SslProtocols.Tls12, UseDefaultCredentials = false }) { Timeout = timeout };
            client.DefaultRequestHeaders.UserAgent.ParseAdd("PowerPointMailMerge/" + BuildInfo.Version);
            return client;
        }

        private static string Hash(string file)
        {
            using (var algorithm = SHA256.Create())
            using (var stream = File.OpenRead(file))
                return BitConverter.ToString(algorithm.ComputeHash(stream)).Replace("-", "");
        }

        /// <summary>Removes the folders of older versions, which nothing uses once this one is running.</summary>
        internal static void RemoveOlderVersions(string folder)
        {
            Version mine;
            if (!Version.TryParse(Path.GetFileName(folder), out mine)) return; // A development copy.
            foreach (var other in Directory.GetDirectories(Path.GetDirectoryName(folder)))
            {
                Version version;
                if (!Version.TryParse(Path.GetFileName(other), out version) || version >= mine) continue;
                try { Directory.Delete(other, true); }
                catch (Exception error) { Log.Write(error); }
            }
        }
    }
}
