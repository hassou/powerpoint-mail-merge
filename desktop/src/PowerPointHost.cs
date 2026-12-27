using System;
using System.IO;
using Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointMailMerge.Desktop
{
    /// <summary>What the pane needs from PowerPoint. Called on PowerPoint's main thread.</summary>
    public interface IMailMergeHost
    {
        byte[] ReadPresentation();
        byte[] ExportPdf(byte[] presentation);
    }

    internal sealed class PowerPointHost : IMailMergeHost
    {
        private readonly PowerPoint.Application application;
        private readonly PowerPoint.DocumentWindow window;

        public PowerPointHost(PowerPoint.Application application, PowerPoint.DocumentWindow window)
        {
            this.application = application;
            this.window = window;
        }

        public byte[] ReadPresentation()
        {
            return InTemporaryFolder(delegate(string folder)
            {
                var copy = Path.Combine(folder, "presentation.pptx");
                window.Presentation.SaveCopyAs(copy, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, MsoTriState.msoFalse);
                return File.ReadAllBytes(copy);
            });
        }

        public byte[] ExportPdf(byte[] presentation)
        {
            return InTemporaryFolder(delegate(string folder)
            {
                var input = Path.Combine(folder, "merge.pptx");
                var output = Path.Combine(folder, "merge.pdf");
                File.WriteAllBytes(input, presentation);

                // This is the user's own PowerPoint session, so its macro setting must be put back.
                var previousSecurity = application.AutomationSecurity;
                PowerPoint.Presentation copy = null;
                try
                {
                    application.AutomationSecurity = MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    copy = application.Presentations.Open(input, MsoTriState.msoTrue, MsoTriState.msoFalse, MsoTriState.msoFalse);
                    copy.ExportAsFixedFormat(
                        output,
                        PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF,
                        PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint,
                        MsoTriState.msoFalse,
                        PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst,
                        PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                        MsoTriState.msoFalse,
                        null,
                        PowerPoint.PpPrintRangeType.ppPrintAll,
                        "",
                        false,
                        true,
                        true,
                        true,
                        false,
                        Type.Missing);
                }
                finally
                {
                    try { if (copy != null) copy.Close(); }
                    finally { application.AutomationSecurity = previousSecurity; }
                }
                if (!File.Exists(output)) throw new InvalidOperationException("PowerPoint did not create a PDF file.");
                return File.ReadAllBytes(output);
            });
        }

        private static byte[] InTemporaryFolder(Func<string, byte[]> work)
        {
            var folder = Path.Combine(Path.GetTempPath(), "PptMailMerge", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try { return work(folder); }
            finally
            {
                try { Directory.Delete(folder, true); }
                catch (Exception error) { Log.Write(error); }
            }
        }
    }
}
