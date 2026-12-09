using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class RefreshAssemblyOrientation
    {
        private const double LegacyUpTolerance = 0.000001;
        public static int Run(string output)
        {
            var json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            string checkpoint = Path.Combine(output, "generation-state.json");
            var state = json.Deserialize<RunState>(File.ReadAllText(checkpoint));
            using (var host = new NativeHost())
            using (var timer = new Timer(ignored => host.Abort(), null, Timeout.Infinite, Timeout.Infinite))
            {
                var application = host.Application;
                foreach (var job in state.Jobs.Values.Where(item => item.Status == "DONE" && item.Model.EndsWith(".SLDASM", StringComparison.OrdinalIgnoreCase)))
                {
                    timer.Change(600000, Timeout.Infinite);
                    int error = 0, warning = 0;
                    var drawing = application.OpenDoc6(job.Result.Drawing, 3, 1, "", ref error, ref warning) as ModelDoc2;
                    if (drawing == null)
                    {
                        throw new InvalidOperationException("Cannot open the generated assembly drawing: " + error);
                    }
                    var document = (DrawingDoc)drawing;
                    var first = (View)document.GetFirstView();
                    var main = first.GetNextView() as View;
                    View old = null;
                    for (var view = main; view != null; view = view.GetNextView() as View)
                    {
                        if (view != main && view.Type == 7)
                        {
                            old = view;
                        }
                    }
                    if (old == null)
                    {
                        throw new InvalidOperationException("No standalone assembly isometric view was found.");
                    }
                    var model = main.ReferencedDocument as ModelDoc2;
                    if (model == null || !Path.GetFullPath(model.GetPathName()).StartsWith(Path.Combine(Path.GetFullPath(output), "Models") + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidOperationException("The drawing must reference its owned model snapshot.");
                    }
                    model.Visible = true;
                    var mainMatrix = (double[])((MathTransform)main.ModelToViewTransform).ArrayData;
                    int upSign = job.Result.IsometricOrientationVersion >= 2 ? job.Result.IsometricUpSign
                        : Math.Abs(mainMatrix[4]) <= LegacyUpTolerance ? 0 : Math.Sign(mainMatrix[4]);
                    if (upSign == 0)
                    {
                        throw new InvalidOperationException("The old checkpoint does not define a vertical direction for this plan view. Regenerate the drawing.");
                    }
                    bool reversed = upSign < 0;
                    var bounds = (double[])old.GetOutline();
                    double targetX = (bounds[0] + bounds[2]) / 2, targetY = (bounds[1] + bounds[3]) / 2;
                    double viewScale = old.ScaleDecimal;
                    drawing.ClearSelection2(true);
                    drawing.Extension.SelectByID2(old.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);
                    drawing.EditDelete();
                    var updated = AssemblyOrientation.CreateIsometric(application, drawing, document, model, reversed, targetX, targetY);
                    updated.UseSheetScale = SwApi.IndependentViewScale;
                    updated.ScaleDecimal = viewScale;
                    updated.SetDisplayMode3(false, SwApi.HiddenLinesRemoved, false, false);
                    drawing.ForceRebuild3(false);
                    var actual = (double[])updated.GetOutline();
                    var position = (double[])updated.Position;
                    updated.Position = new[] { position[0] + targetX - (actual[0] + actual[2]) / 2, position[1] + targetY - (actual[1] + actual[3]) / 2 };
                    var matrix = (double[])((MathTransform)updated.ModelToViewTransform).ArrayData;
                    if (!AssemblyOrientation.IsUpright(matrix, 1, upSign))
                    {
                        throw new InvalidOperationException("The refreshed isometric camera is not upright.");
                    }
                    if (!drawing.Save3(SwApi.SaveSilent, ref error, ref warning))
                    {
                        throw new InvalidOperationException("Cannot save the refreshed drawing: " + error);
                    }
                    if (!string.IsNullOrEmpty(job.Result.Pdf))
                    {
                        bool colour = application.GetUserPreferenceToggle(SwApi.PdfInColour);
                        try
                        {
                            application.SetUserPreferenceToggle(SwApi.PdfInColour, true);
                            var pdf = (ExportPdfData)application.GetExportFileData(SwApi.ExportPdf);
                            pdf.ViewPdfAfterSaving = false;
                            pdf.SetSheets(SwApi.ExportAllSheets, null);
                            if (!drawing.Extension.SaveAs(job.Result.Pdf, 0, 1, pdf, ref error, ref warning))
                            {
                                throw new InvalidOperationException("Cannot export the refreshed review PDF: " + error);
                            }
                        }
                        finally
                        {
                            application.SetUserPreferenceToggle(SwApi.PdfInColour, colour);
                        }
                    }
                    job.Result.IsometricOrientationVersion = 2;
                    job.Result.IsometricUpAxis = 1;
                    job.Result.IsometricUpSign = upSign;
                    job.Result.IsometricOrientationFingerprint = Runner.CodeFingerprint;
                    File.WriteAllText(checkpoint, json.Serialize(state), Encoding.UTF8);
                    Console.WriteLine("REFRESH " + job.Model + "; up=" + matrix[4] + "; camera=" + matrix[5]);
                    application.CloseAllDocuments(true);
                    timer.Change(Timeout.Infinite, Timeout.Infinite);
                }
            }
            return 0;
        }
    }
}
