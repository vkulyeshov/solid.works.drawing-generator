using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static partial class DrawingAudit
    {
        private const int DrawingDocument = 3;
        private const int SilentReadOnlyDetailing = 1 | 2 | 1024;
        private const int SilentReadOnlyResolved = 1 | 2;
        private const double ValueTolerance = 0.00001;
        private const int CircularSketchSegment = 1;
        private const double SectionAreaTolerance = 1e-10;

        private static void AuditPresentation(ModelDoc2 doc, DrawingResult result, List<string> errors)
        {
            if (result.DimensionPresentationVersion == 0)
            {
                return;
            }

            var layers = (LayerMgr)doc.GetLayerManager();
            if (result.CentreLineEntities.Count > 0)
            {
                var axes = layers.GetLayer("SG_CENTRE_LINES") as Layer;
                if (axes == null || !axes.Visible || !axes.Printable)
                {
                    errors.Add("The feature centre-line layer must be visible and printable.");
                }
            }
            var dimensionLayer = layers.GetLayer(SwApi.DimensionLayer) as Layer;
            if (dimensionLayer == null || !dimensionLayer.Visible || !dimensionLayer.Printable || dimensionLayer.Color != SwApi.DarkGrey || dimensionLayer.Width != SwApi.HairlineWeight)
            {
                errors.Add("Thin grey dimension presentation was not saved.");
            }

            if (doc.Extension.GetUserPreferenceInteger(SwApi.VisibleEdgeThickness, SwApi.NoPreferenceOption) != SwApi.ContourLineWeight)
            {
                errors.Add("Visible model contours do not retain their heavier line weight.");
            }

            if (result.EndOnlySectionMarks && doc.Extension.GetUserPreferenceInteger(SwApi.SectionLineDisplayStyle, SwApi.NoPreferenceOption) != SwApi.StandardSectionWithoutConnector)
            {
                errors.Add("The section markers retain a connecting line.");
            }

            if (result.ProfileCircles.Count > 0)
            {
                var profileLayer = layers.GetLayer(SwApi.ProfileCircleLayer) as Layer;
                if (profileLayer == null || !profileLayer.Visible || !profileLayer.Printable || profileLayer.Color != SwApi.Black || profileLayer.Width != SwApi.HairlineWeight)
                {
                    errors.Add("The theoretical profile circle layer is hidden or has the wrong line style.");
                }
            }
        }

        private static void AuditProfileView(View view, DrawingResult result, List<string> errors)
        {
            foreach (var expected in result.CentreLineEntities.Where(line => line.View == view.Name))
            {
                var sketch = (Sketch)view.GetSketch();
                var lines = (sketch.GetSketchSegments() as object[] ?? new object[0]).OfType<SketchSegment>()
                    .Where(segment => segment.GetType() == 0 && segment.Layer == "SG_CENTRE_LINES").Cast<SketchLine>();
                bool found = lines.Any(line =>
                {
                    var start = (SketchPoint)line.GetStartPoint2();
                    var end = (SketchPoint)line.GetEndPoint2();
                    var a = new[] { start.X, start.Y, start.Z };
                    var b = new[] { end.X, end.Y, end.Z };
                    return (Geometry.Distance(a, expected.Start) < ValueTolerance && Geometry.Distance(b, expected.End) < ValueTolerance)
                        || (Geometry.Distance(b, expected.Start) < ValueTolerance && Geometry.Distance(a, expected.End) < ValueTolerance);
                });
                if (!found)
                {
                    errors.Add("A visible slot or feature centre line was not saved in " + view.Name);
                }
            }
            var expectedHatching = result.SectionHatching.FirstOrDefault(item => item.View == view.Name);
            if (expectedHatching != null)
            {
                var hatches = (view.GetFaceHatches() as object[] ?? new object[0]).Cast<FaceHatch>().ToArray();
                var areas = hatches.Select(hatch => hatch.Face.GetArea()).OrderBy(area => area).ToArray();
                if (areas.Length != expectedHatching.Areas.Length || areas.Zip(expectedHatching.Areas, (actual, expected) => Math.Abs(actual - expected)).Any(error => error > SectionAreaTolerance))
                {
                    errors.Add("Section material regions were not all saved with hatching: " + view.Name);
                }

                if (hatches.Any(hatch => hatch.UseMaterialHatch || Math.Abs(hatch.Scale2 - 1) > ValueTolerance || hatch.Definition.Split(';').Count(line => !string.IsNullOrWhiteSpace(line)) != 1))
                {
                    errors.Add("Section hatching is not a uniform single-line pattern: " + view.Name);
                }
            }

            if (result.FullSections.Contains(view.Name))
            {
                var section = view.GetSection() as DrSection;
                if (section == null || section.GetDisplayOnlySurfaceCut())
                {
                    errors.Add("The saved full section omits geometry behind the cutting plane: " + view.Name);
                }
            }

            foreach (var expected in (result.BrokenViews ?? new List<BrokenViewResult>()).Where(item => item.View == view.Name))
            {
                if (!view.IsBroken() || (view.GetBreakLines() as object[] ?? new object[0]).Length
                    < result.BrokenViews.Count(item => item.View == view.Name))
                {
                    errors.Add("The planned native view break was not saved: " + view.Name);
                }
                if (Math.Abs(view.BreakLineGap - BreakPlanner.PaperGap) > ValueTolerance || expected.High <= expected.Low
                    || expected.TrueLength <= expected.High - expected.Low)
                {
                    errors.Add("The saved break gap or true model length is invalid: " + view.Name);
                }
            }

            foreach (var expected in result.ProfileCircles.Where(circle => circle.View == view.Name))
            {
                var sketch = view.GetSketch() as Sketch;
                var segments = sketch == null ? null : sketch.GetSketchSegments() as object[];
                bool found = (segments ?? new object[0]).Cast<SketchSegment>().Any(segment => segment.GetType() == CircularSketchSegment && !segment.ConstructionGeometry && segment.Layer == SwApi.ProfileCircleLayer && Math.Abs(((SketchArc)segment).GetRadius() - expected.SketchRadius) < ValueTolerance && ((((SketchArc)segment).IsCircle() == 0) == expected.PartialArc));
                if (!found)
                {
                    errors.Add("A visible theoretical profile circle was not saved in " + view.Name);
                }
            }
        }
        private static void AuditStandardProducts(DrawingDoc drawing, DrawingResult result, List<string> errors)
        {
            var firstView = (View)drawing.GetFirstView();
            foreach (var table in (firstView.GetTableAnnotations() as object[] ?? new object[0]).OfType<TableAnnotation>())
            {
                AuditItemTableOrder(table, errors);
            }
            if (result.StandardProducts == null || result.StandardProducts.Count == 0)
            {
                return;
            }

            var dataLayer = ((LayerMgr)((ModelDoc2)drawing).GetLayerManager()).GetLayer("SG_BOM_DATA") as Layer;
            if (dataLayer == null || dataLayer.Visible || dataLayer.Printable)
            {
                errors.Add("The native BOM data layer must be hidden and nonprinting.");
            }

            var tables = new List<TableAnnotation>();
            var balloons = new List<string>();
            var view = (View)drawing.GetFirstView();
            while (view != null)
            {
                var annotations = view.GetTableAnnotations() as object[];
                if (annotations != null)
                {
                    tables.AddRange(annotations.Cast<TableAnnotation>());
                }

                var notes = view.GetNotes() as object[];
                if (notes != null)
                {
                    if (result.ItemPositionStyleVersion > 0)
                    {
                        foreach (Note note in notes.Cast<Note>().Where(note => note.IsBomBalloon()))
                        {
                            var annotation = (Annotation)note.GetAnnotation();
                            if ((note.GetBalloonStyle() != SwApi.UnderlinedBalloon && note.GetBalloonStyle() != 0)
                                || annotation.GetLeaderStyle() != SwApi.UnderlinedLeader || annotation.GetArrowHeadCount() == 0
                                || Enumerable.Range(0, annotation.GetArrowHeadCount()).Any(index => annotation.GetArrowHeadStyleAtIndex(index) != SwApi.DotArrow))
                            {
                                errors.Add("A saved item position must use an underlined number and a dot attachment: item=" + note.GetBomBalloonText(true)
                                    + "; style=" + note.GetBalloonStyle() + "; arrowCount=" + annotation.GetArrowHeadCount()
                                    + "; leader=" + annotation.GetLeaderStyle()
                                    + "; arrows=" + string.Join(",", Enumerable.Range(0, annotation.GetArrowHeadCount()).Select(index => annotation.GetArrowHeadStyleAtIndex(index))));
                            }
                        }
                    }
                    balloons.AddRange(notes.Cast<Note>().Where(note => note.IsBomBalloon()).Select(note => note.GetBomBalloonText(true)));
                }

                view = view.GetNextView() as View;
            }

            if (result.ItemPositionStyleVersion > 0)
            {
                foreach (string number in result.ItemPositionNumbers)
                {
                    if (!balloons.Contains(number))
                    {
                        errors.Add("An assembly item position was not saved: " + number);
                    }
                }
                if (balloons.Count != balloons.Distinct().Count())
                {
                    errors.Add("An assembly item position is duplicated between views.");
                }
            }

            foreach (var table in tables)
            {
                for (int heading = 1; heading < table.RowCount; heading++)
                {
                    if (table.Text2[heading, 1, false] != "Стандартні вироби")
                    {
                        continue;
                    }

                    if (!string.IsNullOrWhiteSpace(table.Text2[heading, 0, false]))
                    {
                        errors.Add("The standard products heading has an item number.");
                    }

                    var itemNumbers = Enumerable.Range(1, table.RowCount - 1).Select(row => table.Text2[row, 0, false].Trim()).Where(number => number.Length > 0).ToArray();
                    if (itemNumbers.Distinct().Count() != itemNumbers.Length)
                    {
                        errors.Add("The saved BOM contains duplicate item numbers.");
                    }

                    foreach (string number in balloons.Where(number => !itemNumbers.Contains(number.Trim())))
                    {
                        errors.Add("A native balloon has no matching saved BOM item: " + number);
                    }

                    foreach (var product in result.StandardProducts)
                    {
                        int[] rows = Enumerable.Range(heading + 1, table.RowCount - heading - 1).Where(row => table.Text2[row, 2, false].Trim() == product.Name.Trim()).ToArray();
                        if (rows.Length == 0)
                        {
                            errors.Add("Standard product is absent from its saved section: " + product.Name);
                            continue;
                        }

                        if (product.ItemNumber > 0 && !rows.Any(row => table.Text2[row, 0, false].Trim() == product.ItemNumber.ToString()))
                        {
                            errors.Add("Wrong saved standard product item number: " + product.Name);
                        }

                        if (product.CachedGeometry && (string.IsNullOrEmpty(product.RecoveredPath) || !File.Exists(product.RecoveredPath)))
                        {
                            errors.Add("Recovered component geometry was not persisted: " + product.Name);
                        }

                        int quantity;
                        if (!rows.Any(row => int.TryParse(table.Text2[row, 3, false], out quantity) && quantity == product.Quantity))
                        {
                            errors.Add("Wrong saved standard product quantity: " + product.Name);
                        }
                    }

                    return;
                }
            }

            errors.Add("The standard products section is absent from the saved BOM.");
        }

        private static void AuditItemTableOrder(TableAnnotation table, List<string> errors)
        {
            if ((table.ColumnCount != 4 && table.ColumnCount != 7) || table.Text2[0, 0, false].Trim() != "Поз.")
            {
                return;
            }
            var positions = new List<int>();
            for (int row = 1; row < table.RowCount; row++)
            {
                int position;
                if (int.TryParse(table.Text2[row, 0, false].Trim(), out position))
                {
                    positions.Add(position);
                }
            }
            if (!positions.SequenceEqual(positions.OrderBy(position => position)) || positions.Distinct().Count() != positions.Count)
            {
                errors.Add("Saved parts table positions are not in ascending numeric order.");
            }
        }

        private static string DimensionKey(string name)
        {
            int separator = name.LastIndexOf('@');
            if (separator >= 0 && (name.EndsWith(".SLDDRW", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".Drawing", StringComparison.OrdinalIgnoreCase)))
            {
                return name.Substring(0, separator);
            }

            return name;
        }

        public static int Run(string output, string reviewPdfDirectory = "", string filter = "")
        {
            var json = new JavaScriptSerializer
            {
                MaxJsonLength = int.MaxValue
            };
            var state = json.Deserialize<RunState>(File.ReadAllText(Path.Combine(output, "generation-state.json"), Encoding.UTF8));
            var report = new List<object>();
            int failed = 0;
            using (var host = new NativeHost())
            {
                foreach (var job in state.Jobs.Values.Where(job => job.Status == "DONE" && (string.IsNullOrEmpty(filter) || System.Text.RegularExpressions.Regex.IsMatch(job.Model, filter, System.Text.RegularExpressions.RegexOptions.IgnoreCase))).OrderBy(job => job.Model))
                {
                    if (job.Result.ManufacturingTables.Count > 0 || job.Result.BodyViews.Count > 0)
                    {
                        var manufacturingReport = AuditManufacturingDrawing(host, job, output, reviewPdfDirectory);
                        if (manufacturingReport.errors.Count > 0)
                        {
                            failed++;
                        }
                        report.Add(manufacturingReport);
                        File.WriteAllText(Path.Combine(output, string.IsNullOrEmpty(filter) ? "native-audit.json" : "native-audit-filtered.json"), json.Serialize(report), Encoding.UTF8);
                        Console.WriteLine(manufacturingReport.status + " " + job.Model + "; dimensions=" + manufacturingReport.values.Count + "; errors=" + manufacturingReport.errors.Count);
                        continue;
                    }
                    ModelDoc2 doc = null;
                    var errors = new List<string>();
                    var values = new List<object>();
                    var actualNames = new HashSet<string>();
                    var actualViewNames = new HashSet<string>();
                    var views = new List<object>();
                    var savedViews = new List<View>();
                    var plannedDisplays = new List<DisplayDimension>();
                    string reviewPdf = null;
                    var known = job.Result.Measurements.OfType<Dictionary<string, object>>().Where(item => item.ContainsKey("nativeName")).ToDictionary(item => DimensionKey(Convert.ToString(item["nativeName"])), item => item);
                    try
                    {
                        int error = 0, warning = 0;
                        bool hasRecoveredGeometry = job.Result.StandardProducts.Any(product => product.CachedGeometry);
                        doc = host.Application.OpenDoc6(job.Result.Drawing, DrawingDocument, hasRecoveredGeometry || job.Result.SectionHatching.Count > 0 ? SilentReadOnlyResolved : SilentReadOnlyDetailing, "", ref error, ref warning) as ModelDoc2;
                        if (doc == null)
                        {
                            throw new InvalidOperationException("Cannot reopen saved drawing: " + error);
                        }

                        var drawing = (DrawingDoc)doc;
                        var sheet = (Sheet)drawing.GetCurrentSheet();
                        var properties = (double[])sheet.GetProperties();
                        var expected = SheetPlan.Formats.Single(spec => spec.Name == job.Result.Paper);
                        if (Math.Abs(properties[5] - expected.Width) > ValueTolerance || Math.Abs(properties[6] - expected.Height) > ValueTolerance)
                        {
                            errors.Add("Wrong saved sheet size.");
                        }

                        if (properties[4] != 1)
                        {
                            errors.Add("The sheet does not use first-angle projection.");
                        }

                        var first = (View)drawing.GetFirstView();
                        var notes = first.GetNotes() as object[];
                        var savedNoteTexts = new HashSet<string>(notes == null ? Enumerable.Empty<string>() : notes.Cast<Note>()
                            .Where(note => ((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation).Select(note => note.GetText()));
                        if (notes == null || !notes.Cast<Note>().Any(note => note.GetName() == "DSTU_Designation"))
                        {
                            errors.Add("DSTU title block is absent.");
                        }

                        var layer = ((LayerMgr)doc.GetLayerManager()).GetLayer("SG_MEASUREMENT_REFERENCES") as Layer;
                        if (layer == null || layer.Visible)
                        {
                            errors.Add("Helper geometry layer is not hidden.");
                        }

                        AuditPresentation(doc, job.Result, errors);

                        var view = first.GetNextView() as View;
                        while (view != null)
                        {
                            savedViews.Add(view);
                            actualViewNames.Add(view.Name);
                            AuditProfileView(view, job.Result, errors);
                            if (job.Result.CosmeticThreadViews.Contains(view.Name) && view.GetCThreadCount() == 0)
                            {
                                errors.Add("Native cosmetic thread graphics were not saved: " + view.Name);
                            }
                            var viewNotes = view.GetNotes() as object[];
                            if (viewNotes != null)
                            {
                                foreach (Note note in viewNotes)
                                {
                                    if (((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation)
                                    {
                                        savedNoteTexts.Add(note.GetText());
                                    }
                                }
                            }

                            string reference = view.GetReferencedModelName();
                            string expectedModel = Path.Combine(output, "Models", job.Model);
                            if (!string.Equals(Path.GetFullPath(reference), Path.GetFullPath(expectedModel), StringComparison.OrdinalIgnoreCase))
                            {
                                errors.Add("Wrong referenced model: " + reference);
                            }

                            if (view.Type == 4 && !view.UseParentScale)
                            {
                                errors.Add("A projected view has an independent scale.");
                            }

                            var nativeSection = view.GetSection() as DrSection;
                            views.Add(new { name = view.Name, type = view.Type, model = reference, viewScale = view.ScaleDecimal, cosmeticThreads = view.GetCThreadCount(), modelToView = ((MathTransform)view.ModelToViewTransform).ArrayData,
                                sectionArrows = nativeSection == null ? null : nativeSection.GetArrowInfo(), sectionLabels = nativeSection == null ? null : nativeSection.GetTextInfo(),
                                nativeBreaks = (view.GetBreakLines() as object[] ?? new object[0]).Length });
                            var viewDisplays = new List<DisplayDimension>();
                            var display = view.GetFirstDisplayDimension5() as DisplayDimension;
                            while (display != null)
                            {
                                string name = DimensionKey(display.GetNameForSelection());
                                if (((Annotation)display.GetAnnotation()).Visible == 3 && !known.ContainsKey(name))
                                {
                                    display = display.GetNext5() as DisplayDimension;
                                    continue;
                                }

                                actualNames.Add(name);
                                if (job.Result.CentreLines != null && job.Result.CentreLines.Count > 0)
                                {
                                    if (NativeLayout.DimensionOverlapsCentreLines(display, job.Result.CentreLines))
                                    {
                                        errors.Add("A saved dimension leader overlaps a centre line: " + name);
                                    }
                                }

                                var dimension = display.GetDimension2(0) as Dimension;
                                if (known.ContainsKey(name))
                                {
                                    plannedDisplays.Add(display);
                                    viewDisplays.Add(display);
                                    if (!NativeLayout.DimensionStrokesInsideFrame(display, expected.Width, expected.Height))
                                    {
                                        errors.Add("Dimension graphics overlap the frame or title block: " + name);
                                    }
                                    if (job.Result.CentredDimensions.Select(DimensionKey).Contains(name) && !NativeLayout.TextBetweenArrows(display))
                                    {
                                        errors.Add("A dimension that fits between its arrows has moved outside them: " + name);
                                    }
                                    if (job.Result.RadialTextOutsideViews && NativeLayout.RadialTextOverlapsView(display, view))
                                    {
                                        errors.Add("Radial dimension text overlaps its model view: " + name);
                                    }
                                    if (job.Result.DimensionPresentationVersion > 0 && ((Annotation)display.GetAnnotation()).Layer != SwApi.DimensionLayer)
                                    {
                                        errors.Add("A saved dimension does not use the dimension presentation layer: " + name);
                                    }

                                    var planned = known[name];
                                    double expectedValue = Convert.ToString(planned["unit"]) == "deg" ? Convert.ToDouble(planned["valueDegrees"]) * Math.PI / 180 : Convert.ToDouble(planned["valueMm"]) / 1000;
                                    if (dimension == null || Math.Abs(dimension.SystemValue - expectedValue) > ValueTolerance)
                                    {
                                        errors.Add("Saved measured value differs: " + name);
                                    }

                                    var displayData = (DisplayData)display.GetDisplayData();
                                    values.Add(new { name = name, view = view.Name, expected = expectedValue, actual = dimension == null ? -1 : dimension.SystemValue, textBetweenArrows = NativeLayout.TextBetweenArrows(display), position = ((Annotation)display.GetAnnotation()).GetPosition(), renderedText = Enumerable.Range(0, displayData.GetTextCount()).Select(index => displayData.GetTextAtIndex(index)).ToArray() });
                                }
                                else
                                {
                                    errors.Add("Unplanned native dimension: " + name);
                                }

                                display = display.GetNext5() as DisplayDimension;
                            }

                            if (job.Result.DimensionRowsVersion > 0 && !NativeLayout.RowsAreOrdered(viewDisplays, (double[])view.GetOutline()))
                            {
                                errors.Add("Smaller nested dimensions are not closer to their view: " + view.Name);
                            }
                            view = view.GetNextView() as View;
                        }

                        foreach (string name in known.Keys.Where(name => !actualNames.Contains(name)))
                        {
                            errors.Add("Planned dimension was not saved: " + name);
                        }

                        if (job.Result.RequirementLayoutVersion > 0)
                        {
                            Func<string, string> normalized = text => System.Text.RegularExpressions.Regex.Replace(text ?? "", @"\s+", " ").Trim();
                            var allNotes = (notes ?? new object[0]).OfType<Note>().Concat(savedViews.SelectMany(item => (item.GetNotes() as object[] ?? new object[0]).OfType<Note>()))
                                .Where(note => ((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation).GroupBy(note => note.GetName()).Select(group => group.First()).ToArray();
                            var requirementNotes = allNotes.Where(note => job.Result.TechnicalRequirements.Any(text => normalized(note.GetText()).Contains(normalized(text)))).ToArray();
                            if (requirementNotes.Length == 0)
                            {
                                errors.Add("Cannot identify the saved requirements note for clearance checks.");
                            }
                            foreach (var requirement in requirementNotes)
                            {
                                var boxes = NativeLayout.NoteTextEnvelopes(requirement);
                                var others = allNotes.Where(note => note.GetName() != requirement.GetName()).ToArray();
                                var obstacles = others.SelectMany(NativeLayout.NoteTextEnvelopes).Concat(others.SelectMany(NativeLayout.NoteLeaderEnvelopes))
                                    .Concat(plannedDisplays.SelectMany(NativeLayout.TextEnvelopes)).ToArray();
                                if (boxes.Any(box => obstacles.Any(other => NativeLayout.Overlap(box, other, 0))))
                                {
                                    errors.Add("Saved technical requirements overlap another annotation.");
                                }
                            }
                        }

                        if (job.Result.EndOnlySectionMarks)
                        {
                            var markers = NativeLayout.SectionMarkerEnvelopes(savedViews).ToArray();
                            if (plannedDisplays.Any(display => NativeLayout.DimensionOverlapsSectionMarkers(display, markers)))
                            {
                                errors.Add("A saved dimension overlaps a section marker or its label.");
                            }
                        }

                        foreach (string name in job.Result.FullSections.Concat(job.Result.ProfileCircles.Select(circle => circle.View)).Distinct().Where(name => !actualViewNames.Contains(name)))
                        {
                            errors.Add("A planned profile or section view was not saved: " + name);
                        }

                        foreach (var callout in job.Result.Measurements.OfType<Dictionary<string, object>>().Where(item => item.ContainsKey("noteText")))
                        {
                            if (!savedNoteTexts.Any(text => text.Replace("<MOD-DIAM>", "Ø") == Convert.ToString(callout["noteText"]).Replace("<MOD-DIAM>", "Ø")))
                            {
                                errors.Add("An analytic feature callout was not saved: " + callout["role"]);
                            }
                        }

                        string savedRequirements = System.Text.RegularExpressions.Regex.Replace(string.Join(" ", savedNoteTexts), @"\s+", " ");
                        if (!string.IsNullOrEmpty(job.Result.MaterialSpecification))
                        {
                            string rawMaterial, resolvedMaterial;
                            doc.Extension.CustomPropertyManager[""].Get4("Material", false, out rawMaterial, out resolvedMaterial);
                            if (resolvedMaterial != job.Result.MaterialSpecification && rawMaterial != job.Result.MaterialSpecification)
                            {
                                errors.Add("The supplied material specification was not saved.");
                            }
                        }
                        foreach (string requirement in job.Result.TechnicalRequirements)
                        {
                            string expectedRequirement = System.Text.RegularExpressions.Regex.Replace(requirement.Replace("\\n", " "), @"\s+", " ");
                            if (!savedRequirements.Contains(expectedRequirement))
                            {
                                errors.Add("A supplied model technical requirement was not saved.");
                            }
                        }

                        if (views.Count != job.Result.Views)
                        {
                            errors.Add("Wrong saved view count.");
                        }
                        if (job.Result.IsometricOrientationVersion > 0)
                        {
                            var standalone = savedViews.Where(item => item.Type == 7).ToArray();
                            if (standalone.Length < 2)
                            {
                                errors.Add("The upright assembly isometric view was not saved.");
                            }
                            else
                            {
                                var mainMatrix = (double[])((MathTransform)standalone.First().ModelToViewTransform).ArrayData;
                                var isoMatrix = (double[])((MathTransform)standalone.Last().ModelToViewTransform).ArrayData;
                                bool upright = job.Result.IsometricOrientationVersion >= 2
                                    ? AssemblyOrientation.IsUpright(isoMatrix, job.Result.IsometricUpAxis, job.Result.IsometricUpSign)
                                    : mainMatrix[4] * isoMatrix[4] > 0 && mainMatrix[4] * isoMatrix[5] > 0;
                                if (!upright)
                                {
                                    errors.Add("The saved assembly camera does not follow the main-view up direction.");
                                }
                            }
                        }

                        AuditStandardProducts(drawing, job.Result, errors);
                        if (hasRecoveredGeometry)
                        {
                            var main = first.GetNextView() as View;
                            var assembly = main == null ? null : main.ReferencedDocument as AssemblyDoc;
                            var components = assembly == null ? null : assembly.GetComponents(false) as object[];
                            foreach (var product in job.Result.StandardProducts.Where(product => product.CachedGeometry))
                            {
                                int recoveredInstances = 0;
                                foreach (Component2 component in components ?? new object[0])
                                {
                                    if (component.IsSuppressed() || !Path.GetFileName(component.GetPathName()).Equals(Path.GetFileName(product.RecoveredPath), StringComparison.OrdinalIgnoreCase))
                                    {
                                        continue;
                                    }

                                    object bodyInfo;
                                    var bodies = component.GetBodies3(0, out bodyInfo) as Array;
                                    if (bodies != null && bodies.Length > 0)
                                    {
                                        recoveredInstances++;
                                    }
                                }

                                if (recoveredInstances != product.Quantity)
                                {
                                    errors.Add("Recovered component bodies did not survive reopening: " + product.Name + "; instances=" + recoveredInstances);
                                }
                            }
                        }
                        if (!string.IsNullOrWhiteSpace(reviewPdfDirectory))
                        {
                            Directory.CreateDirectory(reviewPdfDirectory);
                            reviewPdf = Path.Combine(reviewPdfDirectory, Path.GetFileNameWithoutExtension(job.Model) + ".pdf");
                            var pdf = (ExportPdfData)host.Application.GetExportFileData(SwApi.ExportPdf);
                            pdf.ViewPdfAfterSaving = false;
                            pdf.SetSheets(SwApi.ExportAllSheets, null);
                            bool previousColour = host.Application.GetUserPreferenceToggle(SwApi.PdfInColour);
                            try
                            {
                                host.Application.SetUserPreferenceToggle(SwApi.PdfInColour, true);
                                if (!doc.Extension.SaveAs(reviewPdf, SwApi.SaveCurrentVersion, SwApi.SaveSilent, pdf, ref error, ref warning))
                                {
                                    throw new InvalidOperationException("Review PDF export failed: " + error);
                                }
                            }
                            finally
                            {
                                host.Application.SetUserPreferenceToggle(SwApi.PdfInColour, previousColour);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        errors.Add(ex.Message);
                    }
                    finally
                    {
                        if (doc != null)
                        {
                            host.Application.CloseAllDocuments(true);
                        }
                    }

                    if (errors.Count > 0)
                    {
                        failed++;
                    }

                    report.Add(new { model = job.Model, status = errors.Count == 0 ? "PASS" : "FAIL", errors = errors, views = views, values = values, reviewPdf = reviewPdf });
                    File.WriteAllText(Path.Combine(output, string.IsNullOrEmpty(filter) ? "native-audit.json" : "native-audit-filtered.json"), json.Serialize(report), Encoding.UTF8);
                    Console.WriteLine((errors.Count == 0 ? "PASS " : "FAIL ") + job.Model + "; dimensions=" + values.Count + "; errors=" + errors.Count);
                }
            }

            return failed;
        }
    }
}
