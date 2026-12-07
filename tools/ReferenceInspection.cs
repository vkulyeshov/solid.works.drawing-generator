using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;
using Environment = System.Environment;
using Timer = System.Threading.Timer;

namespace SemanticDrawings
{
    public static class ReferenceInspection
    {
        private const int DrawingDocument = 3;
        private const int SilentReadOnly = 3;
        private const int ExportPdf = 1;
        private const int SaveCurrentVersion = 0;
        private const int SaveSilent = 1;
        private const int ExportAllSheets = 1;
        private const int DocumentTimeoutMilliseconds = 150000;
        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer
        {
            MaxJsonLength = int.MaxValue
        };
        private static string Hash(string path)
        {
            using (var algorithm = SHA256.Create())
            {
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    return BitConverter.ToString(algorithm.ComputeHash(stream));
                }
            }
        }

        private static bool Native(string path)
        {
            if (Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
            {
                return false;
            }

            string extension = Path.GetExtension(path).ToLowerInvariant();
            return extension == ".sldprt" || extension == ".sldasm" || extension == ".slddrw";
        }

        private static string Designation(string path)
        {
            return Regex.Match(Path.GetFileName(path), @"^\d{2}\.\d{2}-\d{2}\.\d{3}").Value;
        }

        public static void Remap(SldWorks sw, string folder, string log)
        {
            var files = Directory.GetFiles(folder).Where(Native).ToArray();
            foreach (string file in files)
            {
                var dependencies = sw.GetDocumentDependencies2(file, false, false, false) as Array;
                if (dependencies == null)
                {
                    continue;
                }

                for (int index = 1; index < dependencies.Length; index += 2)
                {
                    string previous = Convert.ToString(dependencies.GetValue(index));
                    if (string.IsNullOrEmpty(previous))
                    {
                        continue;
                    }

                    string replacement = Path.Combine(folder, Path.GetFileName(previous));
                    if (!File.Exists(replacement))
                    {
                        string code = Designation(previous);
                        var matches = files.Where(item => code.Length > 0 && Designation(item) == code && Path.GetExtension(item).Equals(Path.GetExtension(previous), StringComparison.OrdinalIgnoreCase)).ToArray();
                        if (matches.Length == 1)
                        {
                            replacement = matches[0];
                        }
                    }

                    if (!File.Exists(replacement))
                    {
                        File.AppendAllText(log, "SKIP missing reference: " + previous + " | owner=" + Path.GetFileName(file) + Environment.NewLine, Encoding.UTF8);
                        continue;
                    }

                    if (!string.Equals(previous, replacement, StringComparison.OrdinalIgnoreCase) && !sw.ReplaceReferencedDocument(file, previous, replacement))
                    {
                        File.AppendAllText(log, "WARN reference remap rejected: " + previous + " -> " + replacement + Environment.NewLine, Encoding.UTF8);
                    }
                }
            }
        }

        private static object InspectDocument(SldWorks sw, string path, string pdf)
        {
            int error = 0, warning = 0;
            var doc = sw.OpenDoc6(path, DrawingDocument, SilentReadOnly, "", ref error, ref warning) as ModelDoc2;
            if (doc == null)
            {
                throw new InvalidOperationException("Cannot open drawing: " + error);
            }

            try
            {
                var drawing = (DrawingDoc)doc;
                var sheets = new List<object>();
                foreach (string name in (string[])drawing.GetSheetNames())
                {
                    drawing.ActivateSheet(name);
                    var sheet = (Sheet)drawing.GetCurrentSheet();
                    var properties = (double[])sheet.GetProperties();
                    var views = new List<object>();
                    var notes = new List<object>();
                    var view = (View)drawing.GetFirstView();
                    while (view != null)
                    {
                        var annotationNotes = view.GetNotes() as object[];
                        if (annotationNotes != null)
                        {
                            foreach (Note note in annotationNotes)
                            {
                                notes.Add(new { view = view.Name, text = note.GetText(), extent = note.GetExtent() });
                            }
                        }

                        if (view.Type != 1)
                        {
                            var dimensions = new List<object>();
                            var display = view.GetFirstDisplayDimension5() as DisplayDimension;
                            while (display != null)
                            {
                                try
                                {
                                    var dimension = display.GetDimension2(0) as Dimension;
                                    var annotation = display.GetAnnotation() as Annotation;
                                    var data = display.GetDisplayData() as DisplayData;
                                    var fragments = new List<string>();
                                    if (data != null)
                                    {
                                        for (int i = 0; i < data.GetTextCount(); i++)
                                        {
                                            fragments.Add(data.GetTextAtIndex(i));
                                        }
                                    }

                                    dimensions.Add(new { name = display.GetNameForSelection(), type = display.Type2, source = dimension == null ? "" : dimension.FullName, value = dimension == null ? 0 : dimension.SystemValue, position = annotation == null ? null : annotation.GetPosition(), text = fragments.ToArray() });
                                }
                                catch (Exception ex)
                                {
                                    dimensions.Add(new { error = ex.Message });
                                }

                                display = display.GetNext5() as DisplayDimension;
                            }

                            views.Add(new { name = view.Name, type = view.Type, orientation = view.GetOrientationName(), model = view.GetReferencedModelName(), configuration = view.ReferencedConfiguration, bounds = view.GetOutline(), position = view.Position, viewScale = view.ScaleDecimal, transform = ((MathTransform)view.ModelToViewTransform).ArrayData, dimensions = dimensions });
                        }

                        view = view.GetNextView() as View;
                    }

                    sheets.Add(new { name = name, width = properties[5], height = properties[6], scaleNumerator = properties[2], scaleDenominator = properties[3], views = views, notes = notes });
                }

                var export = (ExportPdfData)sw.GetExportFileData(ExportPdf);
                export.ViewPdfAfterSaving = false;
                export.SetSheets(ExportAllSheets, null);
                bool saved = doc.Extension.SaveAs(pdf, SaveCurrentVersion, SaveSilent, export, ref error, ref warning);
                if (!saved)
                {
                    throw new InvalidOperationException("PDF export failed: " + error);
                }

                return new
                {
                    file = Path.GetFileName(path),
                    status = "DONE",
                    pdf = pdf,
                    sheets = sheets
                };
            }
            finally
            {
                sw.CloseDoc(doc.GetTitle());
            }
        }

        public static void Run(string input, string output, string filter)
        {
            Directory.CreateDirectory(output);
            string copies = Path.Combine(output, "input");
            string pdfs = Path.Combine(output, "PDF");
            Directory.CreateDirectory(copies);
            Directory.CreateDirectory(pdfs);
            string log = Path.Combine(output, "inspection.log");
            var originals = Directory.GetFiles(input, "*", SearchOption.AllDirectories).Where(Native).ToArray();
            var hashes = originals.ToDictionary(path => path, Hash);
            foreach (string path in originals)
            {
                string copy = Path.Combine(copies, Path.GetFileName(path));
                if (File.Exists(copy) && Hash(copy) != Hash(path))
                {
                    throw new InvalidOperationException("Duplicate source filename: " + path);
                }

                File.Copy(path, copy, true);
                File.SetAttributes(copy, FileAttributes.Normal);
            }

            NativeHost host = null;
            var report = new List<object>();
            try
            {
                host = new NativeHost();
                Remap(host.Application, copies, log);
                foreach (string path in Directory.GetFiles(copies, "*.SLDDRW").Where(Native).OrderBy(item => item))
                {
                    if (filter.Length > 0 && Path.GetFileName(path).IndexOf(filter, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }

                    Console.WriteLine("Inspecting " + Path.GetFileName(path));
                    if (!host.Alive)
                    {
                        host.Dispose();
                        host = new NativeHost();
                    }

                    int pid = host.ProcessId;
                    using (var timeout = new Timer(delegate (object ignored)
                    {
                        try
                        {
                            System.Diagnostics.Process.GetProcessById(pid).Kill();
                        }
                        catch
                        {
                        }
                    }, null, DocumentTimeoutMilliseconds, Timeout.Infinite))
                    {
                        try
                        {
                            report.Add(InspectDocument(host.Application, path, Path.Combine(pdfs, Path.GetFileNameWithoutExtension(path) + ".pdf")));
                        }
                        catch (Exception ex)
                        {
                            File.AppendAllText(log, "FAIL " + Path.GetFileName(path) + " | " + ex.Message + Environment.NewLine, Encoding.UTF8);
                            report.Add(new { file = Path.GetFileName(path), status = "FAILED", error = ex.Message });
                        }
                    }

                    File.WriteAllText(Path.Combine(output, "references.json"), Json.Serialize(report), Encoding.UTF8);
                }
            }
            finally
            {
                if (host != null)
                {
                    host.Dispose();
                }

                foreach (var original in hashes)
                {
                    if (Hash(original.Key) != original.Value)
                    {
                        throw new InvalidOperationException("Source bytes changed: " + original.Key);
                    }
                }
            }
        }
    }
}
