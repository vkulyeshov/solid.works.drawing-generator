using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class SectionInspection
    {
        private const int DrawingDocument = 3;
        private const int SilentReadOnly = 3;
        private const int InspectionTimeoutMilliseconds = 180000;

        public static void Run(string[] drawings, string output, bool probeStyles)
        {
            var report = new List<object>();
            using (var host = new NativeHost())
            {
                int processId = host.ProcessId;
                using (var timeout = new Timer(delegate(object state)
                {
                    try
                    {
                        System.Diagnostics.Process.GetProcessById(processId).Kill();
                    }
                    catch (InvalidOperationException)
                    {
                    }
                }, null, InspectionTimeoutMilliseconds, Timeout.Infinite))
                {
                    foreach (string path in drawings)
                    {
                        int error = 0, warning = 0;
                        var doc = host.Application.OpenDoc6(path, DrawingDocument, SilentReadOnly, "", ref error, ref warning) as ModelDoc2;
                        if (doc == null)
                        {
                            throw new InvalidOperationException("Cannot inspect drawing: " + error);
                        }

                        var views = new List<object>();
                        var view = ((DrawingDoc)doc).GetFirstView() as View;
                        while (view != null)
                        {
                            var hatches = new List<object>();
                            foreach (FaceHatch hatch in view.GetFaceHatches() as object[] ?? new object[0])
                            {
                                var face = hatch.Face;
                                hatches.Add(new { pattern = hatch.Pattern, definition = hatch.Definition, factor = hatch.Scale2, angle = hatch.Angle, material = hatch.UseMaterialHatch, solid = hatch.SolidFill, layer = hatch.Layer, color = hatch.Color, bounds = face == null ? null : face.GetBox(), area = face == null ? 0 : face.GetArea() });
                            }

                            var section = view.GetSection() as DrSection;
                            views.Add(new { name = view.Name, type = view.Type, outline = view.GetOutline(), transform = ((MathTransform)view.ModelToViewTransform).ArrayData, hatches = hatches, sectionLine = section == null ? null : section.GetLineInfo(), sectionArrows = section == null ? null : section.GetArrowInfo(), surfaceOnly = section != null && section.GetDisplayOnlySurfaceCut(), autoHatch = section != null && section.GetAutoHatch() });
                            Console.WriteLine(view.Name + "; hatches=" + hatches.Count);
                            view = view.GetNextView() as View;
                        }

                        report.Add(new { drawing = path, sectionLineStyle = doc.Extension.GetUserPreferenceInteger(SwApi.SectionLineDisplayStyle, SwApi.NoPreferenceOption), arrowHeight = doc.Extension.GetUserPreferenceDouble(SwApi.SectionArrowHeight, SwApi.NoPreferenceOption), arrowWidth = doc.Extension.GetUserPreferenceDouble(SwApi.SectionArrowWidth, SwApi.NoPreferenceOption), arrowLength = doc.Extension.GetUserPreferenceDouble(SwApi.SectionArrowLength, SwApi.NoPreferenceOption), views = views });
                        File.WriteAllText(output, new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(report), Encoding.UTF8);
                        if (probeStyles)
                        {
                            foreach (int style in new[] { 1, 2 })
                            {
                                doc.Extension.SetUserPreferenceInteger(SwApi.SectionLineDisplayStyle, SwApi.NoPreferenceOption, style);
                                doc.GraphicsRedraw2();
                                var export = (ExportPdfData)host.Application.GetExportFileData(SwApi.ExportPdf);
                                export.ViewPdfAfterSaving = false;
                                export.SetSheets(SwApi.ExportAllSheets, null);
                                string pdf = Path.Combine(Path.GetDirectoryName(output), Path.GetFileNameWithoutExtension(path) + "-style-" + style + ".pdf");
                                if (!doc.Extension.SaveAs(pdf, SwApi.SaveCurrentVersion, SwApi.SaveSilent, export, ref error, ref warning))
                                {
                                    throw new InvalidOperationException("Cannot export section-style probe: " + error);
                                }
                            }
                        }
                        host.Application.CloseAllDocuments(true);
                    }
                }
            }
        }
    }
}
