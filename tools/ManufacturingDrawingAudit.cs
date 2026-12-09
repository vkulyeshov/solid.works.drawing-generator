using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class ManufacturingDrawingAuditReport
    {
        public string model, status, reviewPdf;
        public List<string> errors = new List<string>();
        public List<object> views = new List<object>();
        public List<object> values = new List<object>();
        public List<string> sheets = new List<string>();
        public int stockTables;
    }

    public static partial class DrawingAudit
    {
        private const int ManufacturingAuditTimeoutMilliseconds = 240000;

        private static string NormalizedStockCell(string text)
        {
            return Regex.Replace(text ?? "", @"\s+", "");
        }

        private static ManufacturingDrawingAuditReport AuditManufacturingDrawing(NativeHost host, JobState job, string output, string reviewFolder)
        {
            var report = new ManufacturingDrawingAuditReport { model = job.Model };
            var known = job.Result.Measurements.OfType<Dictionary<string, object>>().Where(item => item.ContainsKey("nativeName"))
                .ToDictionary(item => DimensionKey(Convert.ToString(item["nativeName"])), item => item);
            var actual = new HashSet<string>();
            var tables = new List<TableAnnotation>();
            var savedViews = new List<View>();
            ModelDoc2 doc = null;
            using (var deadline = new Timer(ignored => host.Abort(), null, ManufacturingAuditTimeoutMilliseconds, Timeout.Infinite))
            {
                try
                {
                    int error = 0, warning = 0;
                    doc = host.Application.OpenDoc6(job.Result.Drawing, DrawingDocument, SilentReadOnlyResolved, "", ref error, ref warning) as ModelDoc2;
                    if (doc == null)
                    {
                        throw new InvalidOperationException("Cannot reopen manufacturing drawing: " + error);
                    }
                    var drawing = (DrawingDoc)doc;
                    var names = (string[])drawing.GetSheetNames();
                    report.sheets.AddRange(names);
                    if (job.Result.SheetNames.Length > 0 && !names.SequenceEqual(job.Result.SheetNames))
                    {
                        report.errors.Add("Manufacturing continuation sheets were not preserved.");
                    }
                    AuditPresentation(doc, job.Result, report.errors);
                    var referenceLayer = ((LayerMgr)doc.GetLayerManager()).GetLayer("SG_MEASUREMENT_REFERENCES") as Layer;
                    if (referenceLayer == null || referenceLayer.Visible)
                    {
                        report.errors.Add("Manufacturing reference geometry is not hidden.");
                    }
                    var expectedPaper = SheetPlan.Formats.Single(spec => spec.Name == job.Result.Paper);
                    foreach (string name in names)
                    {
                        drawing.ActivateSheet(name);
                        var sheet = (Sheet)drawing.GetCurrentSheet();
                        var properties = (double[])sheet.GetProperties();
                        if (Math.Abs(properties[5] - expectedPaper.Width) > ValueTolerance || Math.Abs(properties[6] - expectedPaper.Height) > ValueTolerance)
                        {
                            report.errors.Add("Wrong manufacturing sheet format: " + name);
                        }
                        if (properties[4] != 1)
                        {
                            report.errors.Add("Manufacturing sheet does not use first-angle projection: " + name);
                        }
                        var first = (View)drawing.GetFirstView();
                        var frameNotes = (first.GetNotes() as object[] ?? new object[0]).OfType<Note>().ToArray();
                        if (!frameNotes.Any(note => note.GetName() == "DSTU_Designation"))
                        {
                            report.errors.Add("Manufacturing sheet title block is absent: " + name);
                        }
                        var axes = job.Result.SheetCentreLines.ContainsKey(name) ? job.Result.SheetCentreLines[name] : new List<double[]>();
                        foreach (var table in (first.GetTableAnnotations() as object[] ?? new object[0]).OfType<TableAnnotation>())
                        {
                            AuditItemTableOrder(table, report.errors);
                            if (table.ColumnCount == 7 && NormalizedStockCell(table.Text2[0, 1, false]).Contains("Профіль"))
                            {
                                tables.Add(table);
                            }
                        }
                        var sheetViews = new List<View>();
                        for (var view = first.GetNextView() as View; view != null; view = view.GetNextView() as View)
                        {
                            savedViews.Add(view);
                            sheetViews.Add(view);
                            AuditProfileView(view, job.Result, report.errors);
                            var bodyPlan = job.Result.BodyViews.SingleOrDefault(plan => plan.Sheet == name && plan.View == view.Name);
                            string expectedModel = bodyPlan == null ? Path.Combine(output, "Models", job.Model) : bodyPlan.Model;
                            if (!Path.GetFullPath(expectedModel).StartsWith(Path.GetFullPath(Path.Combine(output, "Models")).TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase)
                                || !string.Equals(Path.GetFullPath(view.GetReferencedModelName()), Path.GetFullPath(expectedModel), StringComparison.OrdinalIgnoreCase))
                            {
                                report.errors.Add("Wrong manufacturing view model: " + view.Name);
                            }
                            string[] selected = new string[0];
                            if (bodyPlan != null)
                            {
                                selected = (view.Bodies as object[] ?? new object[0]).Cast<Body2>().Select(body => body.Name).ToArray();
                                if (!selected.OrderBy(value => value).SequenceEqual(bodyPlan.Bodies.OrderBy(value => value)))
                                {
                                    report.errors.Add("Body selection did not survive saving: " + view.Name);
                                }
                            }
                            var outline = (double[])view.GetOutline();
                            if (!SheetPlan.InsideFrame(outline, properties[5], properties[6]))
                            {
                                report.errors.Add("A manufacturing view overlaps the frame or title block: " + view.Name);
                            }
                            report.views.Add(new { sheet = name, view = view.Name, model = expectedModel, bodies = selected, viewScale = view.ScaleDecimal });
                            var displays = new List<DisplayDimension>();
                            for (var display = view.GetFirstDisplayDimension5() as DisplayDimension; display != null; display = display.GetNext5() as DisplayDimension)
                            {
                                string key = DimensionKey(display.GetNameForSelection());
                                if (!known.ContainsKey(key))
                                {
                                    if (((Annotation)display.GetAnnotation()).Visible != SwApi.HiddenAnnotation)
                                    {
                                        report.errors.Add("Unplanned visible manufacturing dimension: " + key);
                                    }
                                    continue;
                                }
                                actual.Add(key);
                                displays.Add(display);
                                var annotation = (Annotation)display.GetAnnotation();
                                var ink = (DisplayData)display.GetDisplayData();
                                if (annotation.Visible == SwApi.HiddenAnnotation || ink == null || ink.GetTextCount() == 0)
                                {
                                    report.errors.Add("Planned manufacturing dimension is not visible: " + key);
                                }
                                var planned = known[key];
                                double expected = Convert.ToString(planned["unit"]) == "deg" ? Convert.ToDouble(planned["valueDegrees"]) * Math.PI / 180 : Convert.ToDouble(planned["valueMm"]) / 1000;
                                var dimension = display.GetDimension2(0) as Dimension;
                                if (dimension == null || Math.Abs(dimension.SystemValue - expected) > ValueTolerance)
                                {
                                    report.errors.Add("Saved manufacturing dimension differs: " + key);
                                }
                                var stock = bodyPlan == null ? null : job.Result.ManufacturingTables.Where(source => source.Model == bodyPlan.Model)
                                    .SelectMany(source => source.Items).FirstOrDefault(item => item.Group == bodyPlan.Group);
                                if (stock != null && Convert.ToString(planned["role"]) == "stock-cut-length" && stock.LengthMm.HasValue
                                    && dimension != null && Math.Abs(dimension.SystemValue * 1000 - stock.LengthMm.Value) > ValueTolerance * 1000)
                                {
                                    report.errors.Add("Saved body length differs from its stock specification: " + key);
                                }
                                if (!NativeLayout.DimensionStrokesInsideFrame(display, properties[5], properties[6])
                                    || NativeLayout.DimensionOverlapsCentreLines(display, axes))
                                {
                                    report.errors.Add("Saved manufacturing dimension has invalid clearance: " + key);
                                }
                                report.values.Add(new { sheet = name, name = key, expected = expected, actual = dimension == null ? -1 : dimension.SystemValue });
                            }
                            if (!NativeLayout.RowsAreOrdered(displays, outline))
                            {
                                report.errors.Add("Manufacturing dimension rows are not ordered: " + view.Name);
                            }
                        }
                        foreach (var planned in job.Result.WeldmentPositions.Where(position => position.Sheet == name))
                        {
                            var note = frameNotes.FirstOrDefault(candidate => candidate.GetName() == planned.Note);
                            var owner = sheetViews.FirstOrDefault(view => view.Name == planned.View);
                            if (note == null || owner == null || note.GetText().Trim() != planned.Position.ToString(CultureInfo.InvariantCulture))
                            {
                                report.errors.Add("A saved cut-list item position is absent or refers to another view: " + planned.Position);
                                continue;
                            }
                            var annotation = (Annotation)note.GetAnnotation();
                            var leader = annotation.GetLeaderPointsAtIndex(0) as Array;
                            var coordinates = leader == null ? new double[0] : leader.Cast<object>().Select(Convert.ToDouble).ToArray();
                            bool attached = Enumerable.Range(0, coordinates.Length / 3).Any(index =>
                                Math.Abs(coordinates[index * 3] - planned.PaperPoint[0]) < ValueTolerance
                                && Math.Abs(coordinates[index * 3 + 1] - planned.PaperPoint[1]) < ValueTolerance);
                            if (!attached || annotation.GetArrowHeadCount() != 1 || annotation.GetArrowHeadStyleAtIndex(0) != SwApi.DotArrow)
                            {
                                report.errors.Add("A saved item leader lost its material-centre dot attachment: " + planned.Position);
                            }
                            var model = owner.ReferencedDocument as ModelDoc2;
                            var body = model == null ? null : ((((PartDoc)model).GetBodies2(0, true) as object[] ?? new object[0])
                                .Cast<Body2>().FirstOrDefault(candidate => candidate.Name == planned.Body));
                            var item = job.Result.ManufacturingTables.SelectMany(source => source.Items)
                                .FirstOrDefault(candidate => candidate.Group == planned.Group && candidate.Position == planned.Position);
                            bool onBody = body != null && (body.GetFaces() as object[] ?? new object[0]).Cast<Face2>().Any(face =>
                            {
                                var point = face.GetClosestPointOn(planned.ModelPoint[0], planned.ModelPoint[1], planned.ModelPoint[2]) as double[];
                                return point != null && Geometry.Distance(point.Take(3).ToArray(), planned.ModelPoint) < ValueTolerance;
                            });
                            if (!onBody || item == null || !item.BodyNames.Contains(planned.Body) || planned.Clearance <= 0)
                            {
                                report.errors.Add("An item leader is not on the correct cut-list body's interior: " + planned.Position);
                            }
                        }
                        for (int firstView = 0; firstView < sheetViews.Count; firstView++)
                        {
                            for (int secondView = firstView + 1; secondView < sheetViews.Count; secondView++)
                            {
                                if (NativeLayout.Overlap((double[])sheetViews[firstView].GetOutline(), (double[])sheetViews[secondView].GetOutline(), 0))
                                {
                                    report.errors.Add("Saved manufacturing views overlap: " + name);
                                }
                            }
                        }
                    }
                    foreach (string missing in known.Keys.Where(key => !actual.Contains(key)))
                    {
                        report.errors.Add("Planned manufacturing dimension is missing: " + missing);
                    }
                    if (savedViews.Count != job.Result.Views)
                    {
                        report.errors.Add("Wrong total manufacturing view count.");
                    }
                    foreach (var source in job.Result.ManufacturingTables)
                    {
                        foreach (var item in source.Items.Where(item => item.StandardProfile))
                        {
                            if (job.Result.BodyViews.Count(view => view.Model == source.Model && view.Group == item.Group) != 1)
                            {
                                report.errors.Add("A verified GOST stock profile retains a redundant end view: " + item.Group);
                            }
                        }
                    }
                    var remainingTables = new List<TableAnnotation>(tables);
                    foreach (var planned in job.Result.ManufacturingTables)
                    {
                        var table = remainingTables.FirstOrDefault(candidate => candidate.RowCount == planned.Items.Count + 1 && planned.Items.Select((item, index) =>
                            NormalizedStockCell(candidate.Text2[index + 1, 1, false]) == NormalizedStockCell(item.Description)
                            && NormalizedStockCell(candidate.Text2[index + 1, 2, false]) == NormalizedStockCell(WeldmentData.Format(item.LengthMm))
                            && NormalizedStockCell(candidate.Text2[index + 1, 3, false]) == (item.Quantity * planned.Quantity).ToString(CultureInfo.InvariantCulture)
                            && NormalizedStockCell(candidate.Text2[index + 1, 4, false]) == NormalizedStockCell(item.Angle1)
                            && NormalizedStockCell(candidate.Text2[index + 1, 5, false]) == NormalizedStockCell(item.Angle2)
                            && NormalizedStockCell(candidate.Text2[index + 1, 6, false]) == NormalizedStockCell(item.Material)).All(value => value));
                        if (table == null)
                        {
                            report.errors.Add("Saved cut-list data differs: " + Path.GetFileName(planned.Model));
                        }
                        else
                        {
                            remainingTables.Remove(table);
                        }
                    }
                    report.stockTables = tables.Count;
                    drawing.ActivateSheet(names[0]);
                    AuditStandardProducts(drawing, job.Result, report.errors);
                    if (!string.IsNullOrWhiteSpace(reviewFolder))
                    {
                        Directory.CreateDirectory(reviewFolder);
                        report.reviewPdf = Path.Combine(reviewFolder, Path.GetFileNameWithoutExtension(job.Model) + ".pdf");
                        PdfExport.Save(host.Application, doc, report.reviewPdf, true);
                    }
                }
                catch (Exception error)
                {
                    report.errors.Add(error.ToString());
                }
                finally
                {
                    host.CloseOwnedDocuments(Console.WriteLine);
                }
            }
            report.status = report.errors.Count == 0 ? "PASS" : "FAIL";
            return report;
        }
    }
}
