using System;
using System.Collections.Generic;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    // Work on the complete native dimension, including its witness lines.
    // The search is bounded: a larger sheet is preferable to endless layout retries.
    public static class NativeLayout
    {
        private const double Clearance = 0.001;
        private const double SearchStep = 0.008;
        private const int SearchRings = 5;
        private const int LineStartX = 4;
        private const int LineStartY = 5;
        private const int LineEndX = 7;
        private const int LineEndY = 8;
        private const double EstimatedGlyphWidth = 0.60;
        private const double NoteClearance = 0.003;
        private const double BaselineSpacing = 0.0045;
        private const double DirectionTolerance = 0.00001;
        private const double CentreLineClearance = 0.001;
        private const double MinimumCoincidentRun = 0.002;
        private const double ParallelDirectionSine = 0.01;
        private const int SectionArrowRecordLength = 6;
        private const int RadialDimension = 5;
        private const int DiameterDimension = 6;
        private const int MaximumRemoteCandidates = 120;
        private const double SectionArrowHalfHeight = 0.0007;
        private const double TextFitArrowAllowance = 0.003;
        private const double FineNormalStep = 0.002;
        private const int FineNormalRings = 20;

        public static double[] SectionTextEnvelope(double x, double y, double height, int characters)
        {
            return new[] { x - Clearance, y - height - Clearance, x + Math.Max(1, characters) * height * EstimatedGlyphWidth + Clearance, y + Clearance };
        }

        public static IEnumerable<double[]> RemotePositions(double[] bounds, double[] original, double width, double height, int normal)
        {
            // Search usable lanes around the owning view, rather than only a
            // fixed radius around an unsuccessful automatic text position.
            double[] along = normal == 1
                ? new[] { original[0], (bounds[0] + bounds[2]) / 2, bounds[0], bounds[2] }
                : new[] { original[1], (bounds[1] + bounds[3]) / 2, bounds[1], bounds[3] };
            int emitted = 0;
            for (int lane = 1; emitted < MaximumRemoteCandidates; lane++)
            {
                double distance = Clearance + lane * SearchStep;
                bool available = false;
                foreach (double edge in normal == 1 ? new[] { bounds[1] - distance, bounds[3] + distance } : new[] { bounds[0] - distance, bounds[2] + distance })
                {
                    if (edge < (normal == 1 ? SheetPlan.FrameBottom : 0.023) || edge > (normal == 1 ? height : width) - 0.007)
                    {
                        continue;
                    }
                    available = true;
                    foreach (double tangent in along)
                    {
                        if (emitted++ >= MaximumRemoteCandidates)
                        {
                            yield break;
                        }
                        yield return normal == 1 ? new[] { tangent, edge } : new[] { edge, tangent };
                    }
                }
                if (!available)
                {
                    yield break;
                }
            }
        }
        private sealed class Ink
        {
            public View Owner;
            public DisplayDimension Display;
            public Annotation Annotation;
            public double Value;
            public bool AllowInside;
            public DimensionRow Row;
            public bool KeepCentred;
            public double[] Region;
            public List<double[]> Text = new List<double[]>();
            public List<double[]> Lines = new List<double[]>();
            public List<double[]> Baselines = new List<double[]>();
            public List<double[]> FutureWitnesses = new List<double[]>();
        }

        public static bool Overlap(double[] a, double[] b, double gap)
        {
            return a[0] < b[2] + gap && a[2] > b[0] - gap && a[1] < b[3] + gap && a[3] > b[1] - gap;
        }

        public static bool SegmentHits(double[] line, double[] box)
        {
            double first = 0, last = 1;
            double dx = line[2] - line[0], dy = line[3] - line[1];
            double[] p =
            {
                -dx,
                dx,
                -dy,
                dy
            };
            double[] q =
            {
                line[0] - box[0],
                box[2] - line[0],
                line[1] - box[1],
                box[3] - line[1]
            };
            for (int index = 0; index < p.Length; index++)
            {
                if (Math.Abs(p[index]) < 1e-12)
                {
                    if (q[index] < 0)
                    {
                        return false;
                    }
                }
                else
                {
                    double t = q[index] / p[index];
                    if (p[index] < 0)
                    {
                        first = Math.Max(first, t);
                    }
                    else
                    {
                        last = Math.Min(last, t);
                    }

                    if (first > last)
                    {
                        return false;
                    }
                }
            }

            return true;
        }

        private static void Read(Ink ink)
        {
            ink.Text.Clear();
            ink.Lines.Clear();
            ink.Baselines.Clear();
            var data = (DisplayData)ink.Display.GetDisplayData();
            for (int index = 0; index < data.GetTextCount(); index++)
            {
                string text = data.GetTextAtIndex(index).Replace("<MOD-DIAM>", "Ø").Replace("<MOD-DEG>", "°").Trim();
                if (text.Length == 0)
                {
                    continue;
                }

                var point = (double[])data.GetTextPositionAtIndex(index);
                double height = data.GetTextHeightAtIndex(index);
                double width = text.Length * height * EstimatedGlyphWidth;
                double angle = data.GetTextAngleAtIndex(index);
                var corners = new List<double[]>();
                foreach (double x in new[]
                {
                    0.0,
                    width
                }

                )
                {
                    foreach (double y in new[]
                    {
                        0.0,
                        height
                    }

                    )
                    {
                        corners.Add(new[] { point[0] + x * Math.Cos(angle) - y * Math.Sin(angle), point[1] + x * Math.Sin(angle) + y * Math.Cos(angle) });
                    }
                }

                ink.Text.Add(new[] { corners.Min(p => p[0]), corners.Min(p => p[1]), corners.Max(p => p[0]), corners.Max(p => p[1]) });
            }

            for (int index = 0; index < data.GetLineCount(); index++)
            {
                var line = (double[])data.GetLineAtIndex2(index);
                ink.Lines.Add(new[] { line[LineStartX], line[LineStartY], line[LineEndX], line[LineEndY] });
            }

            if ((ink.Display.Type2 == 2 || ink.Display.Type2 == 11 || ink.Display.Type2 == 12 || ink.Display.Type2 == 15) && data.GetArrowHeadCount() > 0)
            {
                var arrow = (double[])data.GetArrowHeadAtIndex2(0);
                double length = Math.Sqrt(arrow[3] * arrow[3] + arrow[4] * arrow[4]);
                if (length > DirectionTolerance)
                {
                    foreach (var line in ink.Lines)
                    {
                        double dx = line[2] - line[0], dy = line[3] - line[1];
                        if (Math.Abs(dx * arrow[4] - dy * arrow[3]) / length < DirectionTolerance && Math.Abs((line[0] - arrow[0]) * arrow[4] - (line[1] - arrow[1]) * arrow[3]) / length < DirectionTolerance)
                        {
                            ink.Baselines.Add(line);
                        }
                    }
                }
            }
        }

        public static bool ParallelBaselinesOverlap(double[] a, double[] b, double spacing)
        {
            bool horizontal = Math.Abs(a[3] - a[1]) < DirectionTolerance && Math.Abs(b[3] - b[1]) < DirectionTolerance;
            bool vertical = Math.Abs(a[2] - a[0]) < DirectionTolerance && Math.Abs(b[2] - b[0]) < DirectionTolerance;
            if (horizontal)
            {
                return Math.Abs(a[1] - b[1]) < spacing && Math.Min(Math.Max(a[0], a[2]), Math.Max(b[0], b[2])) - Math.Max(Math.Min(a[0], a[2]), Math.Min(b[0], b[2])) > DirectionTolerance;
            }

            if (vertical)
            {
                return Math.Abs(a[0] - b[0]) < spacing && Math.Min(Math.Max(a[1], a[3]), Math.Max(b[1], b[3])) - Math.Max(Math.Min(a[1], a[3]), Math.Min(b[1], b[3])) > DirectionTolerance;
            }

            return false;
        }

        public static bool CoincidesWithCentreLine(double[] line, double[] axis)
        {
            double ax = axis[2] - axis[0], ay = axis[3] - axis[1];
            double dx = line[2] - line[0], dy = line[3] - line[1];
            double axisLength = Math.Sqrt(ax * ax + ay * ay);
            double lineLength = Math.Sqrt(dx * dx + dy * dy);
            if (axisLength < DirectionTolerance || lineLength < DirectionTolerance)
            {
                return false;
            }

            if (Math.Abs(ax * dy - ay * dx) / (axisLength * lineLength) > ParallelDirectionSine)
            {
                return false;
            }

            double firstDistance = Math.Abs((line[0] - axis[0]) * ay - (line[1] - axis[1]) * ax) / axisLength;
            double lastDistance = Math.Abs((line[2] - axis[0]) * ay - (line[3] - axis[1]) * ax) / axisLength;
            if (Math.Max(firstDistance, lastDistance) >= CentreLineClearance)
            {
                return false;
            }

            double first = ((line[0] - axis[0]) * ax + (line[1] - axis[1]) * ay) / axisLength;
            double last = ((line[2] - axis[0]) * ax + (line[3] - axis[1]) * ay) / axisLength;
            double overlap = Math.Min(axisLength, Math.Max(first, last)) - Math.Max(0, Math.Min(first, last));
            return overlap > MinimumCoincidentRun;
        }

        private static IEnumerable<double[]> DimensionLines(Ink ink)
        {
            bool linear = ink.Display.Type2 == 2 || ink.Display.Type2 == 11 || ink.Display.Type2 == 12 || ink.Display.Type2 == 15;
            // Linear witness extensions can legitimately continue an axis. Protect
            // the dimension baseline itself; radial/diameter leaders use all segments.
            return linear ? ink.Baselines : ink.Lines;
        }

        public static bool DimensionOverlapsCentreLines(DisplayDimension display, IEnumerable<double[]> centreLines)
        {
            var ink = new Ink { Display = display };
            Read(ink);
            return DimensionLines(ink).Any(line => centreLines.Any(axis => CoincidesWithCentreLine(line, axis)));
        }

        public static bool DimensionStrokesInsideFrame(DisplayDimension display, double width, double height)
        {
            var ink = new Ink { Display = display };
            Read(ink);
            return ink.Lines.All(line => SheetPlan.StrokeInsideFrame(line, width, height));
        }

        private static bool Fits(Ink candidate, IEnumerable<Ink> placed, IEnumerable<View> views, double width, double height, IEnumerable<double[]> centreLines)
        {
            if (candidate.Region != null && (candidate.Text.Any(box => box[0] < candidate.Region[0] || box[1] < candidate.Region[1]
                || box[2] > candidate.Region[2] || box[3] > candidate.Region[3])
                || candidate.Lines.Any(line => Math.Min(line[0], line[2]) < candidate.Region[0] || Math.Min(line[1], line[3]) < candidate.Region[1]
                    || Math.Max(line[0], line[2]) > candidate.Region[2] || Math.Max(line[1], line[3]) > candidate.Region[3])))
            {
                return false;
            }
            // Reserve the fixed datum corridors of larger dimensions before
            // placing smaller captions. Moving the large row cannot avoid a
            // small caption that sits directly on its extension line.
            if (candidate.Text.Any(box => candidate.FutureWitnesses.Any(line => SegmentHits(line, box))))
            {
                return false;
            }
            if (candidate.KeepCentred && candidate.Text.Any(box => box[candidate.Row.Tangent] < candidate.Row.Low + Clearance || box[candidate.Row.Tangent + 2] > candidate.Row.High - Clearance))
            {
                return false;
            }
            if (candidate.Row != null && candidate.Row.Group > 0)
            {
                double coordinate = ((double[])candidate.Annotation.GetPosition())[1 - candidate.Row.Tangent];
                if (Math.Sign(coordinate - candidate.Row.GroupCentre) != candidate.Row.Side)
                {
                    return false;
                }
                foreach (var other in placed.Where(item => item.Owner == candidate.Owner && item.Row != null && item.Row.Group == candidate.Row.Group))
                {
                    double otherCoordinate = ((double[])other.Annotation.GetPosition())[1 - other.Row.Tangent];
                    if (!DimensionRows.CorrectOrder(candidate.Row.Length, Math.Abs(coordinate - candidate.Row.GroupCentre), other.Row.Length, Math.Abs(otherCoordinate - other.Row.GroupCentre), BaselineSpacing))
                    {
                        return false;
                    }
                }
            }
            if (DimensionLines(candidate).Any(line => centreLines.Any(axis => CoincidesWithCentreLine(line, axis))))
            {
                return false;
            }

            if (!candidate.AllowInside && candidate.Text.Any(text => Overlap(text, (double[])candidate.Owner.GetOutline(), Clearance)))
            {
                return false;
            }

            if (candidate.Text.Any(box => !SheetPlan.InsideFrame(box, width, height))
                || candidate.Lines.Any(line => !SheetPlan.StrokeInsideFrame(line, width, height)))
            {
                return false;
            }

            foreach (var view in views.Where(view => view != candidate.Owner))
            {
                var box = (double[])view.GetOutline();
                if (candidate.Text.Any(text => Overlap(text, box, Clearance)) || candidate.Lines.Any(line => SegmentHits(line, box)))
                {
                    return false;
                }
            }

            foreach (var other in placed)
            {
                if (candidate.Baselines.Any(line => other.Baselines.Any(existing => ParallelBaselinesOverlap(line, existing, BaselineSpacing))))
                {
                    return false;
                }

                if (candidate.Text.Any(text => other.Text.Any(box => Overlap(text, box, Clearance))))
                {
                    return false;
                }

                if (candidate.Text.Any(text => other.Lines.Any(line => SegmentHits(line, text))))
                {
                    return false;
                }

                if (other.Text.Any(text => candidate.Lines.Any(line => SegmentHits(line, text))))
                {
                    return false;
                }
            }

            return true;
        }

        public static IEnumerable<double[]> SectionMarkerEnvelopes(IEnumerable<View> views)
        {
            foreach (var view in views)
            {
                var section = view.GetSection() as DrSection;
                var arrows = section == null ? null : section.GetArrowInfo() as double[];
                if (arrows == null)
                {
                    continue;
                }

                for (int offset = 0; offset + SectionArrowRecordLength <= arrows.Length; offset += SectionArrowRecordLength)
                {
                    double padding = SectionArrowHalfHeight + Clearance;
                    yield return new[] { Math.Min(arrows[offset], arrows[offset + 3]) - padding, Math.Min(arrows[offset + 1], arrows[offset + 4]) - padding, Math.Max(arrows[offset], arrows[offset + 3]) + padding, Math.Max(arrows[offset + 1], arrows[offset + 4]) + padding };
                }
                var text = section.GetTextInfo() as double[];
                var format = section.GetTextFormat() as TextFormat;
                double textHeight = format == null || format.CharHeight <= 0 ? 0.0035 : format.CharHeight;
                if (text != null)
                {
                    for (int offset = 0; offset + 3 <= text.Length; offset += 3)
                    {
                        yield return SectionTextEnvelope(text[offset], text[offset + 1], textHeight, section.GetLabel().Length);
                    }
                }
            }
        }

        public static bool DimensionOverlapsSectionMarkers(DisplayDimension display, IEnumerable<double[]> markers)
        {
            var ink = new Ink { Display = display };
            Read(ink);
            return markers.Any(marker => ink.Text.Any(text => Overlap(text, marker, Clearance)) || ink.Lines.Any(line => SegmentHits(line, marker)));
        }

        public static bool RadialTextOverlapsView(DisplayDimension display, View view)
        {
            if (display.Type2 != RadialDimension && display.Type2 != DiameterDimension)
            {
                return false;
            }

            var ink = new Ink { Display = display };
            Read(ink);
            return ink.Text.Any(text => Overlap(text, (double[])view.GetOutline(), Clearance));
        }

        public static IEnumerable<double[]> TextEnvelopes(DisplayDimension display)
        {
            var ink = new Ink { Display = display };
            Read(ink);
            return ink.Text;
        }

        public static DimensionRow ReadRow(DisplayDimension display)
        {
            if (display.Type2 != 2 && display.Type2 != 11 && display.Type2 != 12 && display.Type2 != 15)
            {
                return null;
            }
            var data = (DisplayData)display.GetDisplayData();
            if (data.GetArrowHeadCount() < 2)
            {
                return null;
            }
            var first = (double[])data.GetArrowHeadAtIndex2(0);
            var last = (double[])data.GetArrowHeadAtIndex2(1);
            int tangent = Math.Abs(first[0] - last[0]) >= Math.Abs(first[1] - last[1]) ? 0 : 1;
            var position = (double[])((Annotation)display.GetAnnotation()).GetPosition();
            string prefix = display.GetText(SwApi.DimensionPrefix) ?? "";
            return new DimensionRow { Name = display.GetNameForSelection(), Tangent = tangent, Low = Math.Min(first[tangent], last[tangent]), High = Math.Max(first[tangent], last[tangent]), Normal = position[1 - tangent], Diameter = prefix.Contains("<MOD-DIAM>") || prefix.Contains("Ø") };
        }

        public static bool TextBetweenArrows(DisplayDimension display)
        {
            var row = ReadRow(display);
            if (row == null)
            {
                return false;
            }
            return TextEnvelopes(display).All(box => box[row.Tangent] >= row.Low + Clearance && box[row.Tangent + 2] <= row.High - Clearance);
        }

        public static bool RowsAreOrdered(IEnumerable<DisplayDimension> displays, double[] bounds)
        {
            var rows = displays.Select(ReadRow).Where(row => row != null).ToList();
            var coordinates = rows.ToDictionary(row => row.Name, row => row.Normal);
            DimensionRows.Plan(rows, bounds);
            foreach (var group in rows.Where(row => row.Group > 0).GroupBy(row => row.Group))
            {
                var sorted = group.OrderBy(row => row.Length).ToArray();
                if (sorted.Any(row => Math.Sign(coordinates[row.Name] - row.GroupCentre) != row.Side))
                {
                    return false;
                }
                for (int index = 1; index < sorted.Length; index++)
                {
                    if (!DimensionRows.CorrectOrder(sorted[index - 1].Length, Math.Abs(coordinates[sorted[index - 1].Name] - sorted[index - 1].GroupCentre), sorted[index].Length, Math.Abs(coordinates[sorted[index].Name] - sorted[index].GroupCentre), BaselineSpacing))
                    {
                        return false;
                    }
                }
            }
            return true;
        }

        public static double[][] NoteTextEnvelopes(Note note)
        {
            var data = ((Annotation)note.GetAnnotation()).GetDisplayData() as DisplayData;
            if (data == null)
            {
                return new double[0][];
            }
            return Enumerable.Range(0, data.GetTextCount()).Where(index => data.GetTextAtIndex(index).Trim().Length > 0).Select(index =>
            {
                var point = (double[])data.GetTextPositionAtIndex(index);
                double textHeight = data.GetTextHeightAtIndex(index);
                double textWidth = data.GetTextAtIndex(index).Trim().Length * textHeight * EstimatedGlyphWidth;
                double angle = data.GetTextAngleAtIndex(index);
                var corners = new[] { new[] { 0.0, 0.0 }, new[] { textWidth, 0.0 }, new[] { 0.0, textHeight }, new[] { textWidth, textHeight } }
                    .Select(at => new[] { point[0] + at[0] * Math.Cos(angle) - at[1] * Math.Sin(angle), point[1] + at[0] * Math.Sin(angle) + at[1] * Math.Cos(angle) }).ToArray();
                return new[] { corners.Min(at => at[0]) - NoteClearance, corners.Min(at => at[1]) - NoteClearance, corners.Max(at => at[0]) + NoteClearance, corners.Max(at => at[1]) + NoteClearance };
            }).ToArray();
        }

        public static IEnumerable<double[]> NoteLeaderEnvelopes(Note note)
        {
            var data = ((Annotation)note.GetAnnotation()).GetDisplayData() as DisplayData;
            if (data == null)
            {
                yield break;
            }
            for (int index = 0; index < data.GetLineCount(); index++)
            {
                var line = (double[])data.GetLineAtIndex2(index);
                yield return new[] { Math.Min(line[LineStartX], line[LineEndX]) - Clearance, Math.Min(line[LineStartY], line[LineEndY]) - Clearance, Math.Max(line[LineStartX], line[LineEndX]) + Clearance, Math.Max(line[LineStartY], line[LineEndY]) + Clearance };
            }
        }

        private static void ClearViewCaptions(View[] views, Note[] notes, ISet<string> planned, double width, double height, Action<string> diagnostic, ISet<Note> fixedCaptions)
        {
            var witnesses = new List<double[]>();
            foreach (var view in views)
            {
                for (var display = view.GetFirstDisplayDimension5() as DisplayDimension; display != null; display = display.GetNext5() as DisplayDimension)
                {
                    if (planned != null && !planned.Contains(display.GetNameForSelection()))
                    {
                        continue;
                    }
                    var row = ReadRow(display);
                    if (row == null)
                    {
                        continue;
                    }
                    var ink = new Ink { Display = display };
                    Read(ink);
                    witnesses.AddRange(ink.Lines);
                }
            }
            var viewCaptions = views.Where(view => view.GetDetail() != null || view.GetSection() != null)
                .SelectMany(view => (view.GetNotes() as object[] ?? new object[0]).OfType<Note>())
                .Concat(notes.Where(note =>
                {
                    if (fixedCaptions != null && fixedCaptions.Contains(note))
                    {
                        return false;
                    }
                    var data = ((Annotation)note.GetAnnotation()).GetDisplayData() as DisplayData;
                    return data != null && Enumerable.Range(0, data.GetTextCount()).Any(index => System.Text.RegularExpressions.Regex.IsMatch(data.GetTextAtIndex(index), @"\d+\s*:\s*\d+"));
                }))
                .Where(note => ((DisplayData)((Annotation)note.GetAnnotation()).GetDisplayData()).GetLineCount() == 0)
                .GroupBy(note => note.GetName()).Select(group => group.First()).ToArray();
            if (diagnostic != null)
            {
                diagnostic("LAYOUT caption candidates=" + viewCaptions.Length + "; reserved dimension strokes=" + witnesses.Count);
            }
            foreach (var note in viewCaptions)
            {
                var boxes = NoteTextEnvelopes(note);
                if (!boxes.Any(box => witnesses.Any(line => SegmentHits(line, box))))
                {
                    continue;
                }
                if (diagnostic != null)
                {
                    diagnostic("LAYOUT view caption intersects reserved dimension graphics");
                }
                var annotation = (Annotation)note.GetAnnotation();
                var original = (double[])annotation.GetPosition();
                var obstacles = notes.Where(item => item.GetName() != note.GetName()).SelectMany(NoteTextEnvelopes).ToArray();
                var previouslyOverlapping = views.Where(view => boxes.Any(box => Overlap(box, (double[])view.GetOutline(), Clearance))).ToArray();
                bool found = false;
                for (int ring = 1; !found && ring <= SearchRings; ring++)
                {
                    foreach (var direction in new[] { new[] { -1, 0 }, new[] { 1, 0 }, new[] { 0, -1 }, new[] { 0, 1 } })
                    {
                        annotation.SetPosition2(original[0] + direction[0] * ring * SearchStep, original[1] + direction[1] * ring * SearchStep, 0);
                        boxes = NoteTextEnvelopes(note);
                        if (boxes.All(box => SheetPlan.InsideFrame(box, width, height)
                            && !witnesses.Any(line => SegmentHits(line, box))
                            && !obstacles.Any(other => Overlap(box, other, Clearance))
                            && !views.Where(view => !previouslyOverlapping.Contains(view)).Any(view => Overlap(box, (double[])view.GetOutline(), Clearance))))
                        {
                            found = true;
                            if (diagnostic != null)
                            {
                                diagnostic("LAYOUT view caption moved clear of dimension graphics");
                            }
                            break;
                        }
                    }
                }
                if (!found)
                {
                    annotation.SetPosition2(original[0], original[1], original[2]);
                }
            }
        }

        public static int Arrange(ModelDoc2 drawing, IEnumerable<View> source, double width, double height, IEnumerable<Note> notes = null, Action<string> diagnostic = null, ISet<string> planned = null, IEnumerable<double[]> centreLines = null, ICollection<string> centredDimensions = null,
            IEnumerable<double[]> reservedAreas = null, IDictionary<string, double[]> viewRegions = null, ISet<Note> fixedCaptions = null)
        {
            var views = source.ToArray();
            var axes = (centreLines ?? Enumerable.Empty<double[]>()).ToArray();
            if (notes != null)
            {
                var noteArray = notes.ToArray();
                ClearViewCaptions(views, noteArray, planned, width, height, diagnostic, fixedCaptions);
                notes = noteArray;
            }
            var placed = new List<Ink>();
            foreach (var box in reservedAreas ?? Enumerable.Empty<double[]>())
            {
                var reserved = new Ink();
                reserved.Text.Add(box);
                placed.Add(reserved);
            }
            foreach (var envelope in SectionMarkerEnvelopes(views))
            {
                var marker = new Ink();
                marker.Text.Add(envelope);
                placed.Add(marker);
            }
            if (notes != null)
            {
                foreach (var note in notes)
                {
                    var obstacle = new Ink();
                    var data = ((Annotation)note.GetAnnotation()).GetDisplayData() as DisplayData;
                    if (data != null)
                    {
                        // Note.GetExtent includes the leader and is not a text box.
                        // Only rendered glyphs reserve a filled area.
                        for (int index = 0; index < data.GetTextCount(); index++)
                        {
                            string text = data.GetTextAtIndex(index).Trim();
                            if (text.Length == 0)
                            {
                                continue;
                            }

                            var point = (double[])data.GetTextPositionAtIndex(index);
                            double textHeight = data.GetTextHeightAtIndex(index), textWidth = text.Length * textHeight * EstimatedGlyphWidth;
                            double angle = data.GetTextAngleAtIndex(index);
                            var corners = new List<double[]>();
                            foreach (double x in new[]
                            {
                                0.0,
                                textWidth
                            }

                            )
                            {
                                foreach (double y in new[]
                                {
                                    0.0,
                                    textHeight
                                }

                                )
                                {
                                    corners.Add(new[] { point[0] + x * Math.Cos(angle) - y * Math.Sin(angle), point[1] + x * Math.Sin(angle) + y * Math.Cos(angle) });
                                }
                            }

                            obstacle.Text.Add(new[] { corners.Min(p => p[0]) - NoteClearance, corners.Min(p => p[1]) - NoteClearance, corners.Max(p => p[0]) + NoteClearance, corners.Max(p => p[1]) + NoteClearance });
                        }

                        for (int index = 0; index < data.GetLineCount(); index++)
                        {
                            var line = (double[])data.GetLineAtIndex2(index);
                            obstacle.Lines.Add(new[] { line[LineStartX], line[LineStartY], line[LineEndX], line[LineEndY] });
                        }
                    }

                    placed.Add(obstacle);
                }
            }

            int moved = 0;
            foreach (var view in views)
            {
                var displays = new List<DisplayDimension>();
                for (var item = view.GetFirstDisplayDimension5() as DisplayDimension; item != null; item = item.GetNext5() as DisplayDimension)
                {
                    displays.Add(item);
                }
                var rows = displays.Where(item => planned == null || planned.Contains(item.GetNameForSelection())).Select(ReadRow).Where(row => row != null).ToList();
                DimensionRows.Plan(rows, (double[])view.GetOutline());
                var witnessReservations = new Dictionary<string, double[][]>();
                foreach (var item in displays)
                {
                    var row = rows.FirstOrDefault(candidate => candidate.Name == item.GetNameForSelection());
                    if (row == null)
                    {
                        continue;
                    }
                    var originalInk = new Ink { Display = item };
                    Read(originalInk);
                    witnessReservations[row.Name] = DimensionRows.WitnessLines(originalInk.Lines, row.Tangent).ToArray();
                }
                foreach (var display in displays.OrderBy(item => (planned != null && !planned.Contains(item.GetNameForSelection())) || ReadRow(item) == null ? double.MaxValue : ((Dimension)item.GetDimension2(0)).SystemValue))
                {
                    if (planned != null && !planned.Contains(display.GetNameForSelection()))
                    {
                        ((Annotation)display.GetAnnotation()).Visible = 3;
                        if (diagnostic != null)
                        {
                            diagnostic("LAYOUT hidden internal dimension " + display.GetNameForSelection());
                        }

                        continue;
                    }

                    var ink = new Ink
                    {
                        Owner = view,
                        Display = display,
                        Annotation = (Annotation)display.GetAnnotation(),
                        Value = ((Dimension)display.GetDimension2(0)).SystemValue
                    };
                    var original = (double[])ink.Annotation.GetPosition();
                    if (viewRegions != null && viewRegions.ContainsKey(view.Name))
                    {
                        ink.Region = viewRegions[view.Name];
                    }
                    ink.Row = rows.FirstOrDefault(row => row.Name == display.GetNameForSelection());
                    if (ink.Row != null)
                    {
                        foreach (var futureRow in rows.Where(row => row.Length > ink.Row.Length + DirectionTolerance))
                        {
                            ink.FutureWitnesses.AddRange(witnessReservations[futureRow.Name]);
                        }
                        var initialData = (DisplayData)display.GetDisplayData();
                        double textRun = Enumerable.Range(0, initialData.GetTextCount()).Sum(index => initialData.GetTextAtIndex(index).Replace("<MOD-DIAM>", "Ø").Replace("<MOD-DEG>", "°").Trim().Length * initialData.GetTextHeightAtIndex(index) * EstimatedGlyphWidth);
                        ink.KeepCentred = ink.Row.Length > textRun + 2 * (TextFitArrowAllowance + Clearance);
                        if (ink.KeepCentred || ink.Row.Group > 0)
                        {
                            original[ink.Row.Tangent] = ink.Row.Midpoint;
                            original[1 - ink.Row.Tangent] = ink.Row.Normal;
                            ink.Annotation.SetPosition2(original[0], original[1], 0);
                            display.CenterText = ink.KeepCentred;
                        }
                    }
                    Read(ink);
                    bool radial = display.Type2 == RadialDimension || display.Type2 == DiameterDimension;
                    ink.AllowInside = !radial && ink.Text.Any(text => Overlap(text, (double[])view.GetOutline(), 0));
                    bool found = Fits(ink, placed, views, width, height, axes);
                    bool centreLineCollision = DimensionLines(ink).Any(line => axes.Any(axis => CoincidesWithCentreLine(line, axis)));
                    if (!found)
                    {
                        var bounds = (double[])view.GetOutline();
                        foreach (double gap in new[] { 0.0035, 0.0055 })
                        {
                            var candidates = ink.Row != null && ink.Row.Tangent == 1
                                ? new[] { new[] { bounds[0] - gap, original[1] }, new[] { bounds[2] + gap, original[1] }, new[] { original[0], bounds[1] - gap }, new[] { original[0], bounds[3] + gap } }
                                : new[] { new[] { original[0], bounds[1] - gap }, new[] { original[0], bounds[3] + gap }, new[] { bounds[0] - gap, original[1] }, new[] { bounds[2] + gap, original[1] } };
                            foreach (var at in candidates)
                            {
                                ink.Annotation.SetPosition2(at[0], at[1], 0);
                                Read(ink);
                                if (Fits(ink, placed, views, width, height, axes))
                                {
                                    found = true;
                                    moved++;
                                    break;
                                }
                            }
                            if (found)
                            {
                                break;
                            }
                        }
                    }
                    if (!found && ink.Row != null)
                    {
                        foreach (var at in DimensionRows.NormalPositions(original, ink.Row.Tangent, FineNormalStep, FineNormalRings))
                        {
                            ink.Annotation.SetPosition2(at[0], at[1], 0);
                            Read(ink);
                            if (Fits(ink, placed, views, width, height, axes))
                            {
                                found = true;
                                moved++;
                                break;
                            }
                        }
                    }
                    for (int ring = 1; !found && ring <= SearchRings; ring++)
                    {
                        foreach (var direction in new[]
                        {
                            new[]
                            {
                                0,
                                1
                            },
                            new[]
                            {
                                0,
                                -1
                            },
                            new[]
                            {
                                1,
                                0
                            },
                            new[]
                            {
                                -1,
                                0
                            },
                            new[]
                            {
                                1,
                                1
                            },
                            new[]
                            {
                                -1,
                                1
                            },
                            new[]
                            {
                                1,
                                -1
                            },
                            new[]
                            {
                                -1,
                                -1
                            }
                        }

                        )
                        {
                            ink.Annotation.SetPosition2(original[0] + direction[0] * ring * SearchStep, original[1] + direction[1] * ring * SearchStep, 0);
                            Read(ink);
                            if (Fits(ink, placed, views, width, height, axes))
                            {
                                found = true;
                                moved++;
                                break;
                            }
                        }
                    }

                    if (!found)
                    {
                        var bounds = (double[])view.GetOutline();
                        var data = (DisplayData)display.GetDisplayData();
                        var arrow = data.GetArrowHeadCount() > 0 ? data.GetArrowHeadAtIndex2(0) as double[] : null;
                        bool linear = display.Type2 == 2 || display.Type2 == 11 || display.Type2 == 12 || display.Type2 == 15;
                        int normal = arrow == null || Math.Abs(arrow[3]) >= Math.Abs(arrow[4]) ? 1 : 0;
                        for (int ring = 1; !found && ring <= SearchRings; ring++)
                        {
                            double distance = ring * SearchStep + Clearance;
                            var positions = new[]
                            {
                                new[]
                                {
                                    (bounds[0] + bounds[2]) / 2,
                                    bounds[1] - distance
                                },
                                new[]
                                {
                                    (bounds[0] + bounds[2]) / 2,
                                    bounds[3] + distance
                                },
                                new[]
                                {
                                    bounds[0] - distance,
                                    (bounds[1] + bounds[3]) / 2
                                },
                                new[]
                                {
                                    bounds[2] + distance,
                                    (bounds[1] + bounds[3]) / 2
                                }
                            };
                            for (int side = 0; side < positions.Length; side++)
                            {
                                if (linear && (normal == 1 ? side >= 2 : side < 2))
                                {
                                    continue;
                                }

                                ink.Annotation.SetPosition2(positions[side][0], positions[side][1], 0);
                                Read(ink);
                                if (Fits(ink, placed, views, width, height, axes))
                                {
                                    found = true;
                                    moved++;
                                    break;
                                }
                            }
                        }
                    }

                    if (!found)
                    {
                        var bounds = (double[])view.GetOutline();
                        var data = (DisplayData)display.GetDisplayData();
                        var arrow = data.GetArrowHeadCount() > 0 ? data.GetArrowHeadAtIndex2(0) as double[] : null;
                        int normal = arrow == null || Math.Abs(arrow[3]) >= Math.Abs(arrow[4]) ? 1 : 0;
                        foreach (var at in RemotePositions(bounds, original, width, height, normal))
                        {
                            ink.Annotation.SetPosition2(at[0], at[1], 0);
                            Read(ink);
                            if (Fits(ink, placed, views, width, height, axes))
                            {
                                found = true;
                                moved++;
                                break;
                            }
                        }
                    }

                    if (!found)
                    {
                        if (diagnostic != null)
                        {
                            var snapshot = new
                            {
                                candidate = display.GetNameForSelection(),
                                row = ink.Row,
                                keepCentred = ink.KeepCentred,
                                views = views.Select(item => new { name = item.Name, bounds = item.GetOutline() }).ToArray(),
                                candidateText = ink.Text,
                                candidateLines = ink.Lines,
                                candidateBaselines = ink.Baselines,
                                original = original,
                                bounds = (double[])view.GetOutline(),
                                placed = placed.Select(item => new { name = item.Display == null ? "note" : item.Display.GetNameForSelection(), text = item.Text, lines = item.Lines, baselines = item.Baselines }).ToArray()
                            };
                            diagnostic("LAYOUT REJECT " + new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(snapshot));
                        }

                        throw new SheetCapacityException("Native dimension text or witness lines cannot be separated on this sheet: " + display.GetNameForSelection());
                    }

                    if (Math.Abs(((Dimension)display.GetDimension2(0)).SystemValue - ink.Value) > Geometry.ToleranceMetres)
                    {
                        throw new InvalidOperationException("Layout changed a native measured value.");
                    }

                    placed.Add(ink);
                    if (ink.KeepCentred && centredDimensions != null)
                    {
                        centredDimensions.Add(display.GetNameForSelection());
                    }
                    if (centreLineCollision && diagnostic != null)
                    {
                        var final = (double[])ink.Annotation.GetPosition();
                        diagnostic("LAYOUT centre-line clearance: " + display.GetNameForSelection() + "; offset=" + (final[0] - original[0]) + "," + (final[1] - original[1]));
                    }
                }
            }

            return moved;
        }
    }
}
