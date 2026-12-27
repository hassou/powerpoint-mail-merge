using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace PowerPointMailMerge.PdfService
{
    internal static class Program
    {
        private const string Prefix = "https://localhost:49443/";
        private const int MaxUploadBytes = 100 * 1024 * 1024;
        private const int MaxEmailBodyCharacters = 10 * 1024 * 1024;
        private static readonly HashSet<string> AllowedOrigins = LoadAllowedOrigins();
        private static readonly SemaphoreSlim PowerPointLock = new SemaphoreSlim(1, 1);
        private static readonly SemaphoreSlim OfficeComLock = new SemaphoreSlim(1, 1);

        private const int IdleCheckSeconds = 5;
        private static int activeRequests;
        private static int idleSeconds;

        private static int Main(string[] args)
        {
            double idleMinutes;
            if (!TryReadIdleMinutes(args, out idleMinutes))
            {
                Console.Error.WriteLine("Usage: PowerPointMailMerge.PdfService.exe [--idle-minutes <minutes>]");
                return 2;
            }
            Timer idleTimer = null;
            var listener = new HttpListener();
            listener.Prefixes.Add(Prefix);
            try
            {
                listener.Start();
                Console.WriteLine("PowerPoint PDF service is listening on https://localhost:49443/");
                Console.WriteLine("Keep this process running while generating PDFs. Press Ctrl+C to stop.");
                if (idleMinutes > 0)
                {
                    Console.WriteLine("It stops by itself after " + idleMinutes + " minutes without the Mail Merge pane or any requests.");
                    idleTimer = new Timer(delegate { StopWhenIdle(listener, idleMinutes * 60); }, null, IdleCheckSeconds * 1000, IdleCheckSeconds * 1000);
                }
                while (listener.IsListening)
                {
                    HttpListenerContext context;
                    try { context = listener.GetContext(); }
                    catch (HttpListenerException) { break; }
                    catch (ObjectDisposedException) { break; }
                    Interlocked.Increment(ref activeRequests);
                    ThreadPool.QueueUserWorkItem(delegate
                    {
                        try { Handle(context); }
                        finally
                        {
                            Interlocked.Exchange(ref idleSeconds, 0);
                            Interlocked.Decrement(ref activeRequests);
                        }
                    });
                }
                return 0;
            }
            catch (Exception error)
            {
                Log(error);
                Console.Error.WriteLine("The PDF service could not start. Check its HTTPS certificate and URL reservation setup.");
                return 1;
            }
            finally
            {
                if (idleTimer != null) idleTimer.Dispose();
                listener.Close();
            }
        }

        private static bool TryReadIdleMinutes(string[] args, out double minutes)
        {
            minutes = 0;
            if (args.Length == 0) return true;
            return args.Length == 2 && args[0] == "--idle-minutes" &&
                Double.TryParse(args[1], System.Globalization.NumberStyles.AllowDecimalPoint, System.Globalization.CultureInfo.InvariantCulture, out minutes) &&
                minutes > 0;
        }

        // Counts timer ticks rather than clock time, so time the PC spends asleep is not treated as idle.
        private static void StopWhenIdle(HttpListener listener, double limitSeconds)
        {
            if (Volatile.Read(ref activeRequests) > 0)
            {
                Interlocked.Exchange(ref idleSeconds, 0);
                return;
            }
            if (Interlocked.Add(ref idleSeconds, IdleCheckSeconds) < limitSeconds) return;
            try { listener.Stop(); }
            catch (ObjectDisposedException) { }
        }

        private static void Handle(HttpListenerContext context)
        {
            try
            {
                if (!IPAddress.IsLoopback(context.Request.RemoteEndPoint.Address))
                {
                    Respond(context, 403, "Local requests only.");
                    return;
                }
                var origin = context.Request.Headers["Origin"];
                if (origin == null || !AllowedOrigins.Contains(origin))
                {
                    Respond(context, 403, "This add-in origin is not allowed by the PDF service.");
                    return;
                }
                context.Response.Headers["Access-Control-Allow-Origin"] = origin;
                context.Response.Headers["Vary"] = "Origin";
                context.Response.Headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS";
                context.Response.Headers["Access-Control-Allow-Headers"] = "Content-Type";
                context.Response.Headers["Access-Control-Max-Age"] = "600";
                context.Response.Headers["X-Content-Type-Options"] = "nosniff";

                if (context.Request.HttpMethod == "OPTIONS")
                {
                    context.Response.StatusCode = 204;
                    context.Response.Close();
                    return;
                }
                if (context.Request.HttpMethod == "GET" && context.Request.Url.AbsolutePath == "/health")
                {
                    Respond(context, 200, "{\"status\":\"ready\",\"engine\":\"Microsoft PowerPoint\"}", "application/json");
                    return;
                }
                if (context.Request.HttpMethod == "GET" && context.Request.Url.AbsolutePath == "/api/outlook/accounts")
                {
                    Respond(context, 200, new JavaScriptSerializer().Serialize(GetOutlookAccounts()), "application/json; charset=utf-8");
                    return;
                }
                if (context.Request.HttpMethod == "POST" && context.Request.Url.AbsolutePath == "/api/outlook/send")
                {
                    SendOutlookMessage(context.Request);
                    Respond(context, 202, "{\"status\":\"submitted\"}", "application/json; charset=utf-8");
                    return;
                }
                if (context.Request.HttpMethod != "POST" || context.Request.Url.AbsolutePath != "/api/pdf")
                {
                    Respond(context, 404, "Not found.");
                    return;
                }

                var presentationBytes = ReadMultipartPresentation(context.Request);
                var pdf = ExportPdf(presentationBytes);
                context.Response.StatusCode = 200;
                context.Response.ContentType = "application/pdf";
                context.Response.Headers["Content-Disposition"] = "attachment; filename=personalized.pdf";
                context.Response.Headers["Cache-Control"] = "no-store";
                context.Response.ContentLength64 = pdf.Length;
                context.Response.OutputStream.Write(pdf, 0, pdf.Length);
                context.Response.Close();
            }
            catch (InvalidDataException error)
            {
                Respond(context, 400, error.Message);
            }
            catch (Exception error)
            {
                Log(error);
                var message = context.Request.Url.AbsolutePath.StartsWith("/api/outlook/", StringComparison.OrdinalIgnoreCase)
                    ? "Classic Outlook could not send the message. Confirm that Outlook is installed, has a signed-in profile, and the selected account is available."
                    : "PowerPoint could not export this presentation to PDF. Check that desktop PowerPoint is installed and try again.";
                Respond(context, 500, message);
            }
        }

        private static object GetOutlookAccounts()
        {
            OfficeComLock.Wait();
            try
            {
                return RunOnSta(delegate
                {
                    return WithOutlookApplication(delegate(dynamic application)
                    {
                        dynamic session = application.Session;
                        dynamic accounts = session.Accounts;
                        var result = new List<Dictionary<string, string>>();
                        try
                        {
                            for (var index = 1; index <= (int)accounts.Count; index++)
                            {
                                dynamic account = accounts.Item(index);
                                try
                                {
                                    var address = Convert.ToString(account.SmtpAddress) ?? "";
                                    if (address.Length == 0) continue;
                                    result.Add(new Dictionary<string, string>
                                    {
                                        { "email", address },
                                        { "displayName", Convert.ToString(account.DisplayName) ?? address }
                                    });
                                }
                                finally { ReleaseCom(account); }
                            }
                        }
                        finally
                        {
                            ReleaseCom(accounts);
                            ReleaseCom(session);
                        }
                        if (result.Count == 0)
                            throw new InvalidOperationException("No signed-in Outlook accounts were found in the current profile.");
                        return new Dictionary<string, object>
                        {
                            { "accounts", result },
                            { "defaultEmail", result[0]["email"] }
                        };
                    });
                });
            }
            finally { OfficeComLock.Release(); }
        }

        private static void SendOutlookMessage(HttpListenerRequest request)
        {
            var form = ReadMultipartForm(request);
            var recipient = RequiredField(form.Fields, "recipient");
            var subject = RequiredField(form.Fields, "subject");
            var htmlBody = RequiredField(form.Fields, "htmlBody");
            var requestedAccount = form.Fields.ContainsKey("account") ? form.Fields["account"].Trim() : "";
            if (subject.Length > 998) throw new InvalidDataException("The email subject is too long.");
            if (htmlBody.Length > MaxEmailBodyCharacters) throw new InvalidDataException("The email message exceeds the 10 MB limit.");
            try { new MailAddress(recipient); }
            catch (FormatException) { throw new InvalidDataException("Enter a valid recipient email address."); }

            byte[] attachment;
            string[] attachmentNames;
            if (!form.Files.TryGetValue("attachment", out attachment) || attachment.Length < 5 ||
                Encoding.ASCII.GetString(attachment, 0, 5) != "%PDF-")
                throw new InvalidDataException("Attach a valid personalized PDF.");
            if (!form.FileNames.TryGetValue("attachment", out attachmentNames) || attachmentNames.Length == 0)
                throw new InvalidDataException("The PDF attachment name is missing.");
            var attachmentName = Path.GetFileName(attachmentNames[0]);
            if (!attachmentName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The email attachment must be a PDF file.");

            var directory = Path.Combine(Path.GetTempPath(), "PptMailMerge", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var attachmentPath = Path.Combine(directory, "attachment.pdf");
            File.WriteAllBytes(attachmentPath, attachment);
            OfficeComLock.Wait();
            try
            {
                RunOnSta<object>(delegate
                {
                    return WithOutlookApplication<object>(delegate(dynamic application)
                    {
                        dynamic session = application.Session;
                        dynamic accounts = session.Accounts;
                        dynamic selectedAccount = null;
                        dynamic mail = null;
                        try
                        {
                            for (var index = 1; index <= (int)accounts.Count; index++)
                            {
                                dynamic account = accounts.Item(index);
                                var address = Convert.ToString(account.SmtpAddress) ?? "";
                                if (requestedAccount.Length == 0 || address.Equals(requestedAccount, StringComparison.OrdinalIgnoreCase))
                                {
                                    selectedAccount = account;
                                    break;
                                }
                                ReleaseCom(account);
                            }
                            if (selectedAccount == null)
                                throw new InvalidOperationException("The selected sender account is not available in the current Outlook profile.");

                            mail = application.CreateItem((int)Outlook.OlItemType.olMailItem);
                            mail.SendUsingAccount = selectedAccount;
                            mail.To = recipient;
                            mail.Subject = subject;
                            mail.BodyFormat = (int)Outlook.OlBodyFormat.olFormatHTML;
                            var images = new InlineImages(htmlBody, directory);
                            mail.HTMLBody = images.Html;
                            mail.Attachments.Add(attachmentPath, (int)Outlook.OlAttachmentType.olByValue, Type.Missing, attachmentName);
                            images.AttachTo((Outlook.MailItem)mail);
                            mail.Send();
                            return null;
                        }
                        finally
                        {
                            ReleaseCom(mail);
                            ReleaseCom(selectedAccount);
                            ReleaseCom(accounts);
                            ReleaseCom(session);
                        }
                    });
                });
            }
            finally
            {
                OfficeComLock.Release();
                try { Directory.Delete(directory, true); } catch { }
            }
        }

        private static string RequiredField(Dictionary<string, string> fields, string name)
        {
            string value;
            if (!fields.TryGetValue(name, out value) || String.IsNullOrWhiteSpace(value))
                throw new InvalidDataException("The Outlook send request is missing " + name + ".");
            return value;
        }

        private sealed class MultipartForm
        {
            public readonly Dictionary<string, string> Fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, byte[]> Files = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, string[]> FileNames = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        }

        private static MultipartForm ReadMultipartForm(HttpListenerRequest request)
        {
            if (request.ContentLength64 <= 0 || request.ContentLength64 > MaxUploadBytes)
                throw new InvalidDataException("The email request is empty or exceeds the 100 MB service limit.");
            var boundary = request.ContentType == null
                ? null
                : request.ContentType.Split(';').Select(part => part.Trim()).FirstOrDefault(part => part.StartsWith("boundary=", StringComparison.OrdinalIgnoreCase));
            if (boundary == null) throw new InvalidDataException("Send Outlook requests using multipart form data.");
            boundary = boundary.Substring("boundary=".Length).Trim('"');
            byte[] body;
            using (var memory = new MemoryStream())
            {
                var buffer = new byte[81920];
                int read;
                while ((read = request.InputStream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    if (memory.Length + read > MaxUploadBytes) throw new InvalidDataException("The email request exceeds the 100 MB service limit.");
                    memory.Write(buffer, 0, read);
                }
                body = memory.ToArray();
            }

            var marker = Encoding.ASCII.GetBytes("--" + boundary);
            var nextMarker = Encoding.ASCII.GetBytes("\r\n--" + boundary);
            var form = new MultipartForm();
            var position = 0;
            while ((position = Find(body, marker, position)) >= 0)
            {
                position += marker.Length;
                if (position + 1 < body.Length && body[position] == '-' && body[position + 1] == '-') break;
                if (position + 1 < body.Length && body[position] == '\r' && body[position + 1] == '\n') position += 2;
                var headerEnd = Find(body, Encoding.ASCII.GetBytes("\r\n\r\n"), position);
                if (headerEnd < 0) break;
                var headers = Encoding.UTF8.GetString(body, position, headerEnd - position);
                var contentStart = headerEnd + 4;
                var contentEnd = Find(body, nextMarker, contentStart);
                if (contentEnd < 0) break;
                var disposition = headers.Split(new[] { "\r\n" }, StringSplitOptions.None)
                    .FirstOrDefault(line => line.StartsWith("Content-Disposition:", StringComparison.OrdinalIgnoreCase));
                var name = GetDispositionValue(disposition, "name");
                if (!String.IsNullOrEmpty(name))
                {
                    var fileName = GetDispositionValue(disposition, "filename");
                    var length = contentEnd - contentStart;
                    var content = new byte[length];
                    Buffer.BlockCopy(body, contentStart, content, 0, length);
                    if (fileName != null)
                    {
                        form.Files[name] = content;
                        form.FileNames[name] = new[] { fileName };
                    }
                    else form.Fields[name] = Encoding.UTF8.GetString(content);
                }
                position = contentEnd + 2;
            }
            return form;
        }

        private static string GetDispositionValue(string disposition, string key)
        {
            if (disposition == null) return null;
            foreach (var parameter in disposition.Split(';'))
            {
                var parts = parameter.Trim().Split(new[] { '=' }, 2);
                if (parts.Length == 2 && parts[0].Equals(key, StringComparison.OrdinalIgnoreCase))
                    return parts[1].Trim().Trim('"');
            }
            return null;
        }

        private static T RunOnSta<T>(Func<T> operation)
        {
            T result = default(T);
            Exception failure = null;
            var thread = new Thread(new ThreadStart(delegate
            {
                try { result = operation(); }
                catch (Exception error) { failure = error; }
            }));
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            if (failure != null) throw failure;
            return result;
        }

        private static T WithOutlookApplication<T>(Func<dynamic, T> operation)
        {
            var applicationType = Type.GetTypeFromProgID("Outlook.Application", false);
            if (applicationType == null)
                throw new InvalidOperationException("Classic Outlook is not installed. New Outlook does not support this integration.");
            object applicationObject = Activator.CreateInstance(applicationType);
            dynamic application = applicationObject;
            try { return operation(application); }
            finally { ReleaseCom(applicationObject); }
        }

        private static byte[] ReadMultipartPresentation(HttpListenerRequest request)
        {
            if (request.ContentLength64 <= 0 || request.ContentLength64 > MaxUploadBytes)
                throw new InvalidDataException("The presentation is empty or exceeds the 100 MB service limit.");
            var boundary = request.ContentType == null
                ? null
                : request.ContentType.Split(';').Select(part => part.Trim()).FirstOrDefault(part => part.StartsWith("boundary=", StringComparison.OrdinalIgnoreCase));
            if (boundary == null) throw new InvalidDataException("Upload a PowerPoint presentation using multipart form data.");
            boundary = boundary.Substring("boundary=".Length).Trim('"');

            byte[] requestBytes;
            using (var memory = new MemoryStream())
            {
                var buffer = new byte[81920];
                int read;
                while ((read = request.InputStream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    if (memory.Length + read > MaxUploadBytes) throw new InvalidDataException("The presentation exceeds the 100 MB service limit.");
                    memory.Write(buffer, 0, read);
                }
                requestBytes = memory.ToArray();
            }

            var headerEnd = Find(requestBytes, Encoding.ASCII.GetBytes("\r\n\r\n"), 0);
            if (headerEnd < 0) throw new InvalidDataException("The presentation upload could not be read.");
            var headers = Encoding.UTF8.GetString(requestBytes, 0, headerEnd);
            if (headers.IndexOf("name=\"presentation\"", StringComparison.OrdinalIgnoreCase) < 0 ||
                headers.IndexOf(".pptx", StringComparison.OrdinalIgnoreCase) < 0)
                throw new InvalidDataException("Upload the personalized .pptx file in the presentation field.");

            var contentStart = headerEnd + 4;
            var contentEnd = Find(requestBytes, Encoding.ASCII.GetBytes("\r\n--" + boundary), contentStart);
            if (contentEnd <= contentStart) throw new InvalidDataException("The PowerPoint file is missing from the upload.");
            var bytes = new byte[contentEnd - contentStart];
            Buffer.BlockCopy(requestBytes, contentStart, bytes, 0, bytes.Length);
            if (bytes.Length < 4 || bytes[0] != 0x50 || bytes[1] != 0x4b)
                throw new InvalidDataException("The uploaded file is not a valid .pptx package.");
            return bytes;
        }

        private static int Find(byte[] source, byte[] pattern, int start)
        {
            for (var index = start; index <= source.Length - pattern.Length; index++)
            {
                var found = true;
                for (var offset = 0; offset < pattern.Length; offset++)
                    if (source[index + offset] != pattern[offset]) { found = false; break; }
                if (found) return index;
            }
            return -1;
        }

        private static byte[] ExportPdf(byte[] presentationBytes)
        {
            PowerPointLock.Wait();
            var directory = Path.Combine(Path.GetTempPath(), "PptMailMerge", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var input = Path.Combine(directory, "merge.pptx");
            var output = Path.Combine(directory, "merge.pdf");
            File.WriteAllBytes(input, presentationBytes);
            Exception failure = null;
            var worker = new Thread(new ThreadStart(delegate
            {
                Application application = null;
                Presentations presentations = null;
                Presentation presentation = null;
                var ownsApplication = false;
                try
                {
                    var existingPowerPointProcesses = GetPowerPointProcessIds();
                    application = new Application();
                    application.AutomationSecurity = MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    var applicationHandle = new IntPtr(application.HWND);
                    uint applicationProcessId;
                    GetWindowThreadProcessId(applicationHandle, out applicationProcessId);
                    ownsApplication = applicationProcessId != 0 && !existingPowerPointProcesses.Contains((int)applicationProcessId);
                    if (ownsApplication) application.WindowState = PpWindowState.ppWindowMinimized;
                    presentations = application.Presentations;
                    presentation = presentations.Open(input, MsoTriState.msoTrue, MsoTriState.msoFalse, MsoTriState.msoFalse);
                    presentation.ExportAsFixedFormat(
                        output,
                        PpFixedFormatType.ppFixedFormatTypePDF,
                        PpFixedFormatIntent.ppFixedFormatIntentPrint,
                        MsoTriState.msoFalse,
                        PpPrintHandoutOrder.ppPrintHandoutVerticalFirst,
                        PpPrintOutputType.ppPrintOutputSlides,
                        MsoTriState.msoFalse,
                        null,
                        PpPrintRangeType.ppPrintAll,
                        "",
                        false,
                        true,
                        true,
                        true,
                        false,
                        Type.Missing);
                    presentation.Close();
                    Marshal.FinalReleaseComObject(presentation);
                    presentation = null;
                }
                catch (Exception error) { failure = error; }
                finally
                {
                    ReleaseCom(presentation);
                    if (ownsApplication)
                    {
                        try { if (application != null) application.Quit(); } catch { }
                    }
                    ReleaseCom(presentations);
                    ReleaseCom(application);
                }
            }));
            worker.SetApartmentState(ApartmentState.STA);
            try
            {
                worker.Start();
                worker.Join();
                if (failure != null) throw failure;
                if (!File.Exists(output)) throw new InvalidOperationException("PowerPoint did not create a PDF file.");
                return File.ReadAllBytes(output);
            }
            finally
            {
                try { Directory.Delete(directory, true); } catch { }
                PowerPointLock.Release();
            }
        }

        private static void ReleaseCom(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                try { Marshal.FinalReleaseComObject(value); } catch { }
        }

        private static HashSet<int> GetPowerPointProcessIds()
        {
            var processIds = new HashSet<int>();
            foreach (var process in Process.GetProcessesByName("POWERPNT"))
            {
                using (process) processIds.Add(process.Id);
            }
            return processIds;
        }

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);

        private static HashSet<string> LoadAllowedOrigins()
        {
            var defaults = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "https://localhost:3000" };
            var path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "settings.json");
            if (!File.Exists(path)) return defaults;
            try
            {
                var settings = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(path));
                var values = settings["allowedOrigins"] as object[];
                if (values == null || values.Length == 0) return defaults;
                return new HashSet<string>(values.Select(value => Convert.ToString(value)), StringComparer.OrdinalIgnoreCase);
            }
            catch { return defaults; }
        }

        private static void Respond(HttpListenerContext context, int status, string message, string contentType = "text/plain; charset=utf-8")
        {
            try
            {
                var response = Encoding.UTF8.GetBytes(message);
                context.Response.StatusCode = status;
                context.Response.ContentType = contentType;
                context.Response.Headers["Cache-Control"] = "no-store";
                context.Response.ContentLength64 = response.Length;
                context.Response.OutputStream.Write(response, 0, response.Length);
                context.Response.Close();
            }
            catch { }
        }

        private static void Log(Exception error)
        {
            try
            {
                var folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PowerPointMailMerge", "logs");
                Directory.CreateDirectory(folder);
                File.AppendAllText(Path.Combine(folder, "pdf-service.log"), DateTime.UtcNow.ToString("o") + " " + error + Environment.NewLine);
            }
            catch { }
        }
    }
}