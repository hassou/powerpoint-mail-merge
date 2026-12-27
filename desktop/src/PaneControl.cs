using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PowerPointMailMerge.Desktop
{
    /// <summary>
    /// Shows the Mail Merge pages and answers their requests. Everything under Origin is handled
    /// inside this process: no server is started and no port is opened.
    /// </summary>
    [ComVisible(true)]
    [Guid("6E0F3B5C-7C0B-4E0B-9E57-0B8C5D2B7A41")]
    [ProgId("PowerPointMailMerge.Pane")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class PaneControl : UserControl
    {
        private const string Origin = "https://mailmerge.example/";
        private const string SavePath = "/api/save/";
        private static readonly Guid DownloadsFolder = new Guid("374DE290-123F-4565-9164-39C4925E467B");
        private static readonly string InstallFolder = AddIn.InstallFolder;
        private static readonly Dictionary<string, string> ContentTypes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { ".html", "text/html; charset=utf-8" },
            { ".js", "text/javascript; charset=utf-8" },
            { ".css", "text/css; charset=utf-8" },
            { ".png", "image/png" }
        };

        private WebView2 view;
        private readonly Queue<Action> waiting = new Queue<Action>();
        private bool working;
        private IMailMergeHost host;
        private IMailHost mail;
        private Updates updates;

        [ComVisible(false)]
        public WebView2 View { get { return view; } }

        [ComVisible(false)]
        public async void Start(IMailMergeHost mailMergeHost, IMailHost mailHost, Updates updateSource)
        {
            host = mailMergeHost;
            mail = mailHost;
            updates = updateSource;
            try
            {
                CoreWebView2Environment.SetLoaderDllFolderPath(Path.Combine(InstallFolder, IntPtr.Size == 8 ? "x64" : "x86"));
                var data = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PowerPointMailMerge", "WebView2");
                var environment = await CoreWebView2Environment.CreateAsync(null, data);
                view = new WebView2 { Dock = DockStyle.Fill };
                Controls.Add(view);
                await view.EnsureCoreWebView2Async(environment);

                var core = view.CoreWebView2;
                core.AddWebResourceRequestedFilter(Origin + "*", CoreWebView2WebResourceContext.All);
                core.WebResourceRequested += OnRequest;
                core.NewWindowRequested += delegate(object sender, CoreWebView2NewWindowRequestedEventArgs e) { e.Handled = true; };
                core.NavigationStarting += delegate(object sender, CoreWebView2NavigationStartingEventArgs e)
                {
                    e.Cancel = !e.Uri.StartsWith(Origin, StringComparison.OrdinalIgnoreCase);
                };
                core.Navigate(Origin + "taskpane.html");
            }
            catch (Exception error)
            {
                Log.Write(error);
                Controls.Clear();
                Controls.Add(new Label
                {
                    Dock = DockStyle.Fill,
                    Padding = new Padding(16),
                    Text = "Mail Merge could not open.\r\n\r\n" + error.Message
                });
            }
        }

        private void OnRequest(object sender, CoreWebView2WebResourceRequestedEventArgs e)
        {
            var deferral = e.GetDeferral();
            var environment = view.CoreWebView2.Environment;
            var path = new Uri(e.Request.Uri).AbsolutePath;
            var method = e.Request.Method;
            byte[] body = null;
            Exception readFailure = null;
            try { body = ReadAll(e.Request.Content); }
            catch (Exception error) { readFailure = error; }

            Action<Func<CoreWebView2WebResourceResponse>> finish = delegate(Func<CoreWebView2WebResourceResponse> answer)
            {
                try
                {
                    try { e.Response = answer(); }
                    catch (Exception error)
                    {
                        Log.Write(error);
                        var message = error is COMException ? "PowerPoint could not finish this request: " + error.Message : error.Message;
                        e.Response = RespondText(environment, 500, "Error", message);
                    }
                }
                catch (Exception error) { Log.Write(error); }
                finally { deferral.Complete(); }
            };

            if (readFailure == null && path.StartsWith("/api/outlook/", StringComparison.Ordinal))
            {
                AnswerFromOutlook(method, path, body, environment, finish);
                return;
            }
            if (path == "/api/update" || path.StartsWith("/api/update/", StringComparison.Ordinal))
            {
                AnswerUpdate(method, path, environment, finish);
                return;
            }
            // PowerPoint runs its own message loop while exporting, which WebView2 does not allow inside its events.
            Enqueue(delegate
            {
                finish(delegate
                {
                    if (readFailure != null) throw new InvalidOperationException("The request could not be read.", readFailure);
                    string contentType;
                    var content = Answer(method, path, body, out contentType);
                    return content == null ? RespondText(environment, 404, "Not Found", "Not found.") : Respond(environment, 200, "OK", content, contentType);
                });
            });
        }

        // That same message loop could start a second export inside the first, so requests take turns.
        private void Enqueue(Action work)
        {
            waiting.Enqueue(work);
            BeginInvoke(new Action(RunNext));
        }

        private void RunNext()
        {
            if (working || waiting.Count == 0) return;
            working = true;
            try { waiting.Dequeue()(); }
            finally { working = false; }
            if (waiting.Count > 0 && IsHandleCreated) BeginInvoke(new Action(RunNext));
        }

        private async void AnswerFromOutlook(string method, string path, byte[] body, CoreWebView2Environment environment, Action<Func<CoreWebView2WebResourceResponse>> finish)
        {
            CoreWebView2WebResourceResponse response = null;
            Exception failure = null;
            try
            {
                if (method == "GET" && path == "/api/outlook/accounts")
                {
                    var accounts = await mail.GetAccounts();
                    var json = new JavaScriptSerializer().Serialize(new Dictionary<string, object> { { "accounts", accounts }, { "defaultEmail", accounts[0].email } });
                    response = Respond(environment, 200, "OK", Encoding.UTF8.GetBytes(json), "application/json; charset=utf-8");
                }
                else if (method == "POST" && path == "/api/outlook/send")
                {
                    var form = MultipartForm.Read(body);
                    var request = new MailRequest
                    {
                        Account = form.Text("account"),
                        Recipient = form.Text("recipient").Trim(),
                        Subject = form.Text("subject"),
                        HtmlBody = form.Text("htmlBody"),
                        AttachmentName = form.FileName("attachment"),
                        Attachment = form.Bytes("attachment")
                    };
                    request.Validate();
                    await mail.Send(request);
                    response = Respond(environment, 202, "Accepted", Encoding.UTF8.GetBytes("{\"status\":\"submitted\"}"), "application/json");
                }
                else response = RespondText(environment, 404, "Not Found", "Not found.");
            }
            catch (Exception error) { failure = error; }
            finish(delegate
            {
                if (failure != null) throw new InvalidOperationException(failure.Message, failure);
                return response;
            });
        }

        private async void AnswerUpdate(string method, string path, CoreWebView2Environment environment, Action<Func<CoreWebView2WebResourceResponse>> finish)
        {
            CoreWebView2WebResourceResponse response = null;
            Exception failure = null;
            try
            {
                if (method == "GET" && path == "/api/update")
                    response = Respond(environment, 200, "OK", Encoding.UTF8.GetBytes(new JavaScriptSerializer().Serialize(await updates.Check())), "application/json; charset=utf-8");
                else if (method == "POST" && path == "/api/update/install")
                {
                    await updates.Install();
                    response = RespondText(environment, 200, "OK", "Installed.");
                }
                else if (method == "POST" && path == "/api/update/notes")
                {
                    updates.ShowNotes();
                    response = RespondText(environment, 200, "OK", "Opened.");
                }
                else response = RespondText(environment, 404, "Not Found", "Not found.");
            }
            catch (System.Net.Http.HttpRequestException error) { failure = new InvalidOperationException("The update could not be downloaded. Check your internet connection.", error); }
            catch (Exception error) { failure = error; }
            finish(delegate
            {
                if (failure != null) throw new InvalidOperationException(failure.Message, failure);
                return response;
            });
        }

        private byte[] Answer(string method, string path, byte[] body, out string contentType)
        {
            if (method == "GET" && path == "/health")
            {
                contentType = "application/json";
                return Encoding.UTF8.GetBytes("{\"status\":\"ready\"}");
            }
            if (method == "GET" && path == "/api/version")
            {
                contentType = "text/plain; charset=utf-8";
                return Encoding.UTF8.GetBytes(BuildInfo.Version);
            }
            if (method == "GET" && path == "/api/presentation")
            {
                contentType = "application/octet-stream";
                return host.ReadPresentation();
            }
            if (method == "POST" && path == "/api/pdf")
            {
                contentType = "application/pdf";
                return host.ExportPdf(MultipartForm.Read(body).Bytes("presentation"));
            }
            if (method == "POST" && path.StartsWith(SavePath, StringComparison.Ordinal))
            {
                contentType = "text/plain; charset=utf-8";
                return Encoding.UTF8.GetBytes(SavePdf(Uri.UnescapeDataString(path.Substring(SavePath.Length)), MultipartForm.Read(body).Bytes("file")));
            }
            contentType = null;
            return method == "GET" ? ReadPage(path, out contentType) : null;
        }

        // Browser downloads drop files without an error in larger batches, so PDFs are written here instead.
        private static string SavePdf(string requestedName, byte[] pdf)
        {
            var name = SafeName.For(requestedName);
            IntPtr folderPointer;
            Marshal.ThrowExceptionForHR(SHGetKnownFolderPath(DownloadsFolder, 0, IntPtr.Zero, out folderPointer));
            var folder = Marshal.PtrToStringUni(folderPointer);
            Marshal.FreeCoTaskMem(folderPointer);

            for (var copy = 0; ; copy++)
            {
                var file = Path.Combine(folder, name + (copy == 0 ? "" : " (" + copy + ")") + ".pdf");
                if (File.Exists(file)) continue;
                using (var stream = new FileStream(file, FileMode.CreateNew)) stream.Write(pdf, 0, pdf.Length);
                return file;
            }
        }

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath([MarshalAs(UnmanagedType.LPStruct)] Guid folder, uint flags, IntPtr token, out IntPtr path);

        private static byte[] ReadPage(string path, out string contentType)
        {
            var root = Path.Combine(InstallFolder, "web") + Path.DirectorySeparatorChar;
            var file = Path.GetFullPath(root + Uri.UnescapeDataString(path).TrimStart('/'));
            if (!ContentTypes.TryGetValue(Path.GetExtension(file), out contentType)) return null;
            return file.StartsWith(root, StringComparison.OrdinalIgnoreCase) && File.Exists(file) ? File.ReadAllBytes(file) : null;
        }

        private static byte[] ReadAll(Stream stream)
        {
            if (stream == null) return new byte[0];
            using (var memory = new MemoryStream())
            {
                stream.CopyTo(memory);
                return memory.ToArray();
            }
        }

        private static CoreWebView2WebResourceResponse RespondText(CoreWebView2Environment environment, int status, string reason, string message)
        {
            return Respond(environment, status, reason, Encoding.UTF8.GetBytes(message), "text/plain; charset=utf-8");
        }

        private static CoreWebView2WebResourceResponse Respond(CoreWebView2Environment environment, int status, string reason, byte[] content, string contentType)
        {
            return environment.CreateWebResourceResponse(new MemoryStream(content), status, reason,
                "Content-Type: " + contentType + "\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff");
        }
    }
}
