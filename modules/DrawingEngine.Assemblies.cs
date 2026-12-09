using System;
using System.Collections.Generic;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private const int MaximumAssemblyBoreGroups = 3;
        private const double MinimumAssemblyPitch = 0.002;
        private const double ItemNumberHeight = 0.0045;
        private const double ItemPointSize = 0.0008;
        private const double NearAssemblyLane = 0.006;
        private const double FarAssemblyLane = 0.014;
        private const double SlotAxisOverrun = 0.003;
        private const double HorizontalSectionMarkerLane = 0.048;
        private const double SectionMarkerLeftLimit = 0.026;
        private const double SectionMarkerRightMargin = 0.012;

        private void AssemblySlotAxes(Context context)
        {
            foreach (var profile in geometry.AssemblyProfiles.Where(profile => Math.Abs(Enumerable.Range(0, 3).Sum(axis => profile.Normal[axis] * context.Matrix[axis * 3 + 2])) > Geometry.AxisCosine))
            {
                foreach (var slot in profile.Boundaries.Where(ProfilePlanner.Slot))
                {
                    var arcs = slot.Edges.Where(edge => edge.Kind == "circle").ToArray();
                    var a = Transform(arcs[0].Center, context.Matrix);
                    var b = Transform(arcs[1].Center, context.Matrix);
                    foreach (var line in PresentationGeometry.SlotAxes(a, b, arcs[0].Radius * context.View.ScaleDecimal, SlotAxisOverrun))
                    {
                        GuideLine(context, new[] { line[0], line[1], 0 }, new[] { line[2], line[3], 0 }, "SG_CENTRE_LINES");
                    }
                }
            }
        }

        private double[] AssemblyPaperBounds(Context context)
        {
            var points = Enumerable.Range(0, 8).Select(index => PaperPoint(context, Enumerable.Range(0, 3).Select(axis => geometry.Bounds[axis + (((index >> axis) & 1) * 3)]).ToArray())).ToArray();
            return new[] { points.Min(point => point[0]), points.Min(point => point[1]), points.Max(point => point[0]), points.Max(point => point[1]) };
        }

        private void AssemblyOverall(Context context, int axis, string side, string role)
        {
            int physical = Enumerable.Range(0, 3).OrderByDescending(index => Math.Abs(context.Matrix[index * 3 + axis])).First();
            var bounds = AssemblyPaperBounds(context);
            var label = axis == 0 ? new[] { (bounds[0] + bounds[2]) / 2, bounds[1] - FarAssemblyLane, 0 }
                : new[] { side == "left" ? bounds[0] - FarAssemblyLane : bounds[2] + FarAssemblyLane, (bounds[1] + bounds[3]) / 2, 0 };
            Span(context, Extreme(physical, false), Extreme(physical, true), axis, side, role, 1, label);
        }

        public static void StyleItemPosition(Note note)
        {
            note.SetBalloon(SwApi.UnderlinedBalloon, 2);
            var annotation = (Annotation)note.GetAnnotation();
            annotation.Layer = "-None-";
            annotation.UseDocDispLeader = false;
            annotation.LeaderLineStyle = SwApi.SolidLine;
            annotation.LeaderThickness = SwApi.HairlineWeight;
            annotation.SetLeader3(SwApi.UnderlinedLeader, 0, false, false, false, false);
            var font = (TextFormat)annotation.GetTextFormat(0);
            font.TypeFaceName = "GOST Type BU";
            font.CharHeight = ItemNumberHeight;
            annotation.SetTextFormat(0, false, font);
            for (int index = 0; index < annotation.GetArrowHeadCount(); index++)
            {
                annotation.SetArrowHeadStyleAtIndex(index, SwApi.DotArrow);
                annotation.SetArrowHeadSizeAtIndex(index, false, ItemPointSize, ItemPointSize, ItemPointSize);
            }
        }

        public static AutoBalloonOptions ItemPositionOptions(DrawingDoc document, bool ignoreMultiple)
        {
            var options = document.CreateAutoBalloonOptions();
            options.Layout = SwApi.TopBalloonLayout;
            options.IgnoreMultiple = ignoreMultiple;
            options.Style = SwApi.UnderlinedBalloon;
            options.Size = 2;
            options.UpperTextContent = 1;
            options.InsertMagneticLine = false;
            options.LeaderAttachmentToFaces = true;
            return options;
        }

        private void SupplementItemPositions(Context main, AutoBalloonOptions options, IEnumerable<Note> primary)
        {
            var numbers = new HashSet<string>(primary.Where(note => note.IsBomBalloon()).Select(note => note.GetBomBalloonText(true).Trim()));
            var mainBounds = AssemblyPaperBounds(main);
            foreach (var context in viewContexts.Where(context => context.View != main.View && !context.SkipReferenceCollection))
            {
                drawing.ClearSelection2(true);
                sheetDocument.ActivateView("");
                drawing.Extension.SelectByID2(context.View.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);
                var added = (sheetDocument.AutoBalloon5(ItemPositionOptions(sheetDocument, false)) as object[] ?? new object[0]).OfType<Note>().ToArray();
                var bounds = AssemblyPaperBounds(context);
                int retained = 0;
                foreach (var note in added)
                {
                    var annotation = (Annotation)note.GetAnnotation();
                    if (!numbers.Add(note.GetBomBalloonText(true).Trim()))
                    {
                        drawing.ClearSelection2(true);
                        annotation.Select3(false, null);
                        drawing.EditDelete();
                        continue;
                    }
                    StyleItemPosition(note);
                    bool lower = bounds[3] < mainBounds[1];
                    annotation.SetPosition2(lower ? 0.032 : Math.Min(sheetWidth - 0.016, bounds[2] + ObjectGap),
                        lower ? bounds[3] + NearAssemblyLane + retained * LanePitch : bounds[3] + 0.012 - retained * LanePitch, 0);
                    layoutNotes.Add(note);
                    retained++;
                }
                log("BOM supplementary positions=" + retained + "; view=" + context.View.Name);
            }
            result.ItemPositionNumbers.AddRange(numbers.OrderBy(number => number));
        }

        private void AssemblyViews(ModelDoc2 model)
        {
            Context main, lower, end = null;
            if (geometry.AxialAssembly)
            {
                end = MakeView(FaceView(geometry.Axis), sheetWidth * 0.78, sheetHeight * 0.75, sheetWidth * 0.34, sheetHeight * 0.34, 1, false);
                main = AssemblySection(end, sheetWidth * 0.30, sheetHeight * 0.75, true);
                lower = ProjectedView(main, sheetWidth * 0.30, sheetHeight * 0.32, sheetWidth * 0.48, sheetHeight * 0.43);
            }
            else
            {
                main = MakeView(LongAssembly ? FaceView(SheetPlan.BroadAssemblyFaceAxis(geometry)) : "*Front",
                    sheetWidth * (LongAssembly ? 0.50 : 0.30), sheetHeight * (LongAssembly ? 0.77 : 0.75),
                    LongAssembly ? sheetWidth - WideViewMargin : sheetWidth * 0.48,
                    sheetHeight * (LongAssembly ? 0.20 : 0.34), 1, false);
                if (LongAssembly && main.View.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
                {
                    throw new SheetCapacityException("The complete longitudinal assembly view needs a wider sheet.");
                }
                lower = AssemblySection(main, sheetWidth * (LongAssembly ? 0.50 : 0.30), sheetHeight * 0.285);
                MakeView("*Isometric", sheetWidth * (LongAssembly ? 0.25 : 0.80), sheetHeight * (LongAssembly ? 0.50 : 0.80),
                    sheetWidth * 0.32, sheetHeight * 0.32, 0.5, false);
            }
            AssemblyOverall(main, 0, "bottom", "overall-width");
            RepeatedElementCallouts(main);
            AssemblyOverall(main, 1, "right", "overall-height");
            if (main.Break == null)
            {
                AssemblyOverall(lower, 0, "bottom", "overall-width");
            }
            if (end == null)
            {
                AssemblyOverall(lower, 1, "left", "overall-depth");
            }
            if (end != null)
            {
                AssemblyOverall(end, 0, "bottom", "overall-depth");
                AssemblyOverall(end, 1, "left", "overall-height");
            }
            AssemblyFunctionalDimensions(main, lower);
            AssemblyProfileDimensions(new[] { main, lower, end }.Where(context => context != null).ToArray());
            foreach (var span in AssemblyGeometry.SupportProjections(geometry))
            {
                int axis = Math.Abs(main.Matrix[span.Axis * 3]) > Geometry.AxisCosine ? 0 : 1;
                var bounds = AssemblyPaperBounds(main);
                var midpoint = Transform(span.A.Zip(span.B, (a, b) => (a + b) / 2).ToArray(), main.Matrix);
                var label = axis == 0 ? new[] { midpoint[0], bounds[1] - NearAssemblyLane, 0 }
                    : new[] { bounds[2] + NearAssemblyLane, midpoint[1], 0 };
                Span(main, span.A, span.B, axis, axis == 0 ? "bottom" : "right", span.Role, 1, label);
            }
            foreach (var thread in geometry.AssemblyThreads)
            {
                ThreadCallout(main, thread, 1, null);
            }
            AssemblyAxialDiameters(main, end);
            AssemblyPartsList(main, model);
        }

        private void AssemblyProfileDimensions(Context[] contexts)
        {
            foreach (var profile in geometry.AssemblyProfiles)
            {
                var context = contexts.FirstOrDefault(view => Math.Abs(Enumerable.Range(0, 3).Sum(axis => profile.Normal[axis] * view.Matrix[axis * 3 + 2])) > Geometry.AxisCosine);
                if (context == null)
                {
                    continue;
                }
                var slots = AssemblyGeometry.MountingSlots(profile);
                if (slots.Length > 0)
                {
                    foreach (var span in slots)
                    {
                        int axis = Math.Abs(context.Matrix[span.Axis * 3]) > Geometry.AxisCosine ? 0 : 1;
                        var midpoint = span.A.Zip(span.B, (a, b) => (a + b) / 2).ToArray();
                        var bounds = AssemblyPaperBounds(context);
                        double[] label = span.Internal ? Transform(midpoint, context.Matrix)
                            : axis == 0 ? new[] { Transform(midpoint, context.Matrix)[0], bounds[1] - NearAssemblyLane, 0 }
                            : new[] { bounds[0] - NearAssemblyLane, Transform(midpoint, context.Matrix)[1], 0 };
                        Span(context, span.A, span.B, axis, axis == 0 ? "bottom" : "left", span.Role, 1, label);
                    }
                    int normal = Geometry.Dominant(profile.Normal);
                    var thicknessView = contexts.LastOrDefault(view => Math.Abs(view.Matrix[normal * 3 + 1]) > Geometry.AxisCosine);
                    var planes = geometry.Planes.Where(plane => plane.ComponentKey == profile.ComponentKey && Math.Abs(plane.Normal[normal]) > Geometry.AxisCosine).ToArray();
                    if (thicknessView != null && planes.Length > 1)
                    {
                        Span(thicknessView, planes.OrderBy(plane => plane.Origin[normal]).First().Origin, planes.OrderBy(plane => plane.Origin[normal]).Last().Origin, 1, "right", "support-thickness", 1);
                    }
                }
                else
                {
                    // The support width and its projection below the mounting plane are installation sizes.
                    // Its manufacturing height belongs on the component drawing.
                    int physical = Enumerable.Range(0, 3).OrderByDescending(index => Math.Abs(context.Matrix[index * 3])).First();
                    var a = Enumerable.Range(0, 3).Select(index => (profile.Bounds[index] + profile.Bounds[index + 3]) / 2).ToArray();
                    var b = (double[])a.Clone();
                    a[physical] = profile.Bounds[physical];
                    b[physical] = profile.Bounds[physical + 3];
                    var bounds = AssemblyPaperBounds(context);
                    var midpoint = Transform(a.Zip(b, (first, last) => (first + last) / 2).ToArray(), context.Matrix);
                    var label = new[] { midpoint[0], bounds[1] + NearAssemblyLane, 0 };
                    Span(context, a, b, 0, "bottom", "support-envelope", 1, label);
                }
            }
        }

        private void AssemblyAxialDiameters(Context main, Context end)
        {
            if (!geometry.AxialAssembly)
            {
                return;
            }
            foreach (var cylinder in AssemblyGeometry.MatingDiameters(geometry))
            {
                var center = (double[])cylinder.Origin.Clone();
                center[geometry.Axis] = (cylinder.Low + cylinder.High) / 2;
                var a = center.Select((value, axis) => value - cylinder.Radius * main.Matrix[axis * 3 + 1]).ToArray();
                var b = center.Select((value, axis) => value + cylinder.Radius * main.Matrix[axis * 3 + 1]).ToArray();
                string key = "assembly-fit|" + Geometry.Key(cylinder.Radius);
                DerivedLinear(main, a, b, 1, "left", cylinder.Bore ? "assembly-inner-fit-diameter" : "assembly-outer-fit-diameter", 1, key, true);
            }
            if (end == null)
            {
                return;
            }
            var pattern = AssemblyGeometry.PitchPattern(geometry);
            if (pattern != null)
            {
                var bounds = AssemblyPaperBounds(end);
                PitchCircle(end, pattern.Center, pattern.Radius, pattern.Count, true, null, new[] { sheetWidth - 0.024, bounds[3] + 0.012, 0 });
            }
        }

        private void PlaceAssemblySectionCaptions()
        {
            var sheet = (Sheet)sheetDocument.GetCurrentSheet();
            var properties = (double[])sheet.GetProperties2();
            double sheetScale = properties[2] / properties[3];
            foreach (var context in viewContexts.Where(context => result.FullSections.Contains(context.View.Name)))
            {
                var bounds = context.Bounds;
                foreach (var note in (context.View.GetNotes() as object[] ?? new object[0]).OfType<Note>())
                {
                    if (note.GetText().Contains("РОЗРІЗ"))
                    {
                        note.SetText(SheetPlan.SectionCaption(note.GetText(), context.View.ScaleDecimal, sheetScale,
                            result.RotatedSections.Contains(context.View.Name)));
                        ((Annotation)note.GetAnnotation()).SetPosition2(sheetWidth * 0.52, bounds[1] - 0.004, 0);
                    }
                }
            }
        }

        private Context AssemblySection(Context main, double x, double y, bool axialEndParent = false)
        {
            var origin = !LongAssembly && geometry.AxisOrigin != null ? geometry.AxisOrigin
                : Enumerable.Range(0, 3).Select(axis => (geometry.Bounds[axis] + geometry.Bounds[axis + 3]) / 2).ToArray();
            // Native cutting geometry uses true, unfolded coordinates, just like
            // dimension references. SolidWorks folds it with the parent view.
            var at = Transform(origin, main.Matrix);
            bool horizontal = LongAssembly || (!axialEndParent && Math.Abs(main.Matrix[geometry.Axis * 3]) >= Math.Abs(main.Matrix[geometry.Axis * 3 + 1]));
            var bodyBounds = main.Break == null ? AssemblyPaperBounds(main) : UnbrokenBounds(main.Matrix);
            // Keep horizontal cut-end labels beyond the vertical dimension lanes.
            // A label on the silhouette would obstruct every possible witness line.
            double left = bodyBounds[0] - HorizontalSectionMarkerLane;
            double right = bodyBounds[2] + HorizontalSectionMarkerLane;
            if (main.Break == null)
            {
                left = Math.Max(SectionMarkerLeftLimit, left);
                right = Math.Min(sheetWidth - SectionMarkerRightMargin, right);
            }
            var a = horizontal ? new[] { left, at[1], 0 } : new[] { at[0], bodyBounds[1] - NearAssemblyLane, 0 };
            var b = horizontal ? new[] { right, at[1], 0 } : new[] { at[0], bodyBounds[3] + NearAssemblyLane, 0 };
            var sketch = (Sketch)main.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            a = Transform(a, matrix);
            b = Transform(b, matrix);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(main.View.Name);
            main.View.FocusLocked = true;
            var cutting = ReferenceLine(a[0], a[1], 0, b[0], b[1], 0);
            cutting.Select4(false, null);
            var view = sheetDocument.CreateSectionViewAt5(x, y, 0, "А", SwApi.SectionNotAligned, null, 0) as View;
            main.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create the functional assembly section.");
            }
            view.RemoveAlignment();
            view.UseSheetScale = SwApi.IndependentViewScale;
            view.ScaleDecimal = main.View.ScaleDecimal;
            var section = (DrSection)view.GetSection();
            section.SetDisplayOnlySurfaceCut(false);
            section.ExcludeFasteners = true;
            view.SetDisplayMode3(false, SwApi.HiddenLinesRemoved, false, false);
            drawing.ForceRebuild3(false);
            var breakState = FitAssemblySection(view, x, y, main.View.ScaleDecimal, main.Break);
            var context = new Context { View = view, Break = breakState };
            Refresh(context);
            if (!SheetPlan.InsideFrame(context.Bounds, sheetWidth, sheetHeight))
            {
                throw new SheetCapacityException("The full section overlaps the border or title block.");
            }
            viewContexts.Add(context);
            result.Views++;
            result.FullSections.Add(view.Name);
            return context;
        }

        private void AssemblyFunctionalDimensions(Context main, Context section)
        {
            foreach (var gap in geometry.AssemblyGaps)
            {
                var context = new[] { main, section }.FirstOrDefault(view => Math.Max(Math.Abs(view.Matrix[gap.Axis * 3]), Math.Abs(view.Matrix[gap.Axis * 3 + 1])) > Geometry.AxisCosine);
                if (context == null)
                {
                    continue;
                }
                int axis = Math.Abs(context.Matrix[gap.Axis * 3]) > Geometry.AxisCosine ? 0 : 1;
                var bounds = AssemblyPaperBounds(context);
                var midpoint = Transform(gap.A.Zip(gap.B, (a, b) => (a + b) / 2).ToArray(), context.Matrix);
                var label = axis == 0 ? new[] { midpoint[0], bounds[1] - NearAssemblyLane, 0 }
                    : new[] { bounds[0] - NearAssemblyLane, midpoint[1], 0 };
                Span(context, gap.A, gap.B, axis, axis == 0 ? "bottom" : "left", "opposed-face-clearance", 1, label);
            }
            var holes = geometry.Cylinders.Where(cylinder => cylinder.Bore && cylinder.FullCircle)
                .Where(cylinder => new[] { main, section }.Any(view => Math.Abs(view.Matrix[cylinder.Direction * 3 + 2]) > Geometry.AxisCosine))
                .GroupBy(cylinder => cylinder.ComponentType + "|" + cylinder.Direction + "|" + Geometry.Key(cylinder.Radius))
                .OrderByDescending(group => group.Count()).Take(MaximumAssemblyBoreGroups);
            foreach (var group in holes)
            {
                var members = group.GroupBy(Geometry.CylinderKey).Select(items => items.First()).ToArray();
                foreach (var context in new[] { main, section })
                {
                    if (Math.Abs(context.Matrix[group.First().Direction * 3 + 2]) < Geometry.AxisCosine)
                    {
                        continue;
                    }
                    var chosen = members.OrderByDescending(item => Transform(item.Origin, context.Matrix)[0] + Transform(item.Origin, context.Matrix)[1]).First();
                    string key = "assembly-bore|" + chosen.ComponentType + "|" + chosen.Direction + "|" + Geometry.Key(chosen.Radius);
                    DerivedCircle(context, chosen.Origin, chosen.Radius, "right", "mounting-bore", members.Length, key);
                    for (int axis = 0; axis < 2; axis++)
                    {
                        var ordered = members.OrderBy(item => Transform(item.Origin, context.Matrix)[axis]).ToArray();
                        if (ordered.Length > 1 && Math.Abs(Transform(ordered.First().Origin, context.Matrix)[axis] - Transform(ordered.Last().Origin, context.Matrix)[axis]) / context.View.ScaleDecimal >= MinimumAssemblyPitch)
                        {
                            Span(context, ordered.First().Origin, ordered.Last().Origin, axis, axis == 0 ? "bottom" : "left", "mounting-hole-pitch", 1);
                        }
                    }
                }
            }
        }
    }
}
