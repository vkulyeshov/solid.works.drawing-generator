using System;
using System.IO;
using System.Text;
using System.Runtime.InteropServices;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class PdfExport
    {
        private const string PdfHeader = "%PDF-";

        public static bool IsPdf(string path)
        {
            if (!File.Exists(path))
            {
                return false;
            }
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                var header = new byte[PdfHeader.Length];
                return stream.Read(header, 0, header.Length) == header.Length && Encoding.ASCII.GetString(header) == PdfHeader;
            }
        }

        // Export the existing drawing, including every sheet and its saved colours.
        // Publish only a complete PDF so an unsuccessful retry keeps the old file.
        public static int Save(SldWorks application, ModelDoc2 drawing, string output, bool overwrite)
        {
            if (drawing.GetType() != SwApi.DrawingDocument)
            {
                throw new ArgumentException("PDF export requires an open drawing document.");
            }
            string folder = Path.GetDirectoryName(Path.GetFullPath(output));
            Directory.CreateDirectory(folder);
            if (File.Exists(output) && !overwrite)
            {
                throw new IOException("Target PDF already exists: " + output);
            }
            string temporary = Path.Combine(folder, ".pdf-export-" + Guid.NewGuid().ToString("N") + ".pdf");
            var drawingDocument = (DrawingDoc)drawing;
            string originalSheet = ((Sheet)drawingDocument.GetCurrentSheet()).GetName();
            bool previousColour = application.GetUserPreferenceToggle(SwApi.PdfInColour);
            try
            {
                var options = (ExportPdfData)application.GetExportFileData(SwApi.ExportPdf);
                options.ExportAs3D = false;
                options.ViewPdfAfterSaving = false;
                var names = (string[])drawingDocument.GetSheetNames();
                var sheets = new DispatchWrapper[names.Length];
                for (int index = 0; index < names.Length; index++)
                {
                    if (!drawingDocument.ActivateSheet(names[index]))
                    {
                        throw new InvalidOperationException("Cannot activate drawing sheet: " + names[index]);
                    }
                    sheets[index] = new DispatchWrapper(drawingDocument.GetCurrentSheet());
                }
                if (sheets.Length == 0 || !options.SetSheets(SwApi.ExportSpecifiedSheets, sheets))
                {
                    throw new InvalidOperationException("SolidWorks could not select every drawing sheet for PDF export.");
                }
                application.SetUserPreferenceToggle(SwApi.PdfInColour, true);
                int error = 0, warning = 0;
                if (!drawing.Extension.SaveAs(temporary, SwApi.SaveCurrentVersion, SwApi.SaveSilent, options, ref error, ref warning)
                    || !IsPdf(temporary))
                {
                    throw new InvalidOperationException("PDF save failed; error flags=" + error + "; warning flags=" + warning);
                }
                if (File.Exists(output))
                {
                    if (!overwrite)
                    {
                        throw new IOException("Target PDF appeared during export: " + output);
                    }
                    File.Replace(temporary, output, null);
                }
                else
                {
                    File.Move(temporary, output);
                }
                return warning;
            }
            finally
            {
                try
                {
                    application.SetUserPreferenceToggle(SwApi.PdfInColour, previousColour);
                    drawingDocument.ActivateSheet(originalSheet);
                }
                finally
                {
                    if (File.Exists(temporary))
                    {
                        File.Delete(temporary);
                    }
                }
            }
        }
    }
}
