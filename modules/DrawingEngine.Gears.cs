using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private const int GearProfilePrecision = 3;
        private const double ToothDetailMagnification = 4;
        private const double ToothDetailMargin = 0.0015;

        private GearPlan GearProfileDimensions(Context context)
        {
            var plan = GearPlanner.Build(geometry);
            if (plan == null)
            {
                return null;
            }
            GearPlanner.OrientSection(geometry, plan, context.Matrix);

            if (DerivedCircle(context, plan.Pockets.Center, plan.RootRadius, "top", "tooth-root-diameter", 1, "tooth-root-diameter", true, true))
            {
                committedDisplay.SetPrecision3(GearProfilePrecision, GearProfilePrecision, GearProfilePrecision, GearProfilePrecision);
            }

            // The pocket-centre pitch circle is distinct from the root circle.
            // Both are derived from the repeated profile, never from a filename.
            PitchCircle(context, plan.Pockets.Center, plan.Pockets.PitchRadius, plan.Pockets.Count, true);
            if (committedDisplay != null)
            {
                committedDisplay.SetPrecision3(GearProfilePrecision, GearProfilePrecision, GearProfilePrecision, GearProfilePrecision);
            }

            if (plan.Bevel != null)
            {
                foreach (var boundary in new[] { plan.Bevel.LowFace, plan.Bevel.HighFace }.GroupBy(edge => Geometry.Key(edge.Radius)).Select(group => group.First()))
                {
                    DrawProfileCircle(context, boundary.Center, boundary.Radius);
                }
            }

            var arc = context.Circles.Where(circle => Math.Abs(circle.Radius - plan.Pockets.FeatureRadius) < Geometry.ToleranceMetres).OrderBy(circle => circle.Paper[0]).FirstOrDefault();
            if (arc != null && Diameter(context, arc, "left", "tooth-pocket-diameter", plan.Pockets.Count))
            {
                committedDisplay.SetPrecision3(GearProfilePrecision, GearProfilePrecision, GearProfilePrecision, GearProfilePrecision);
            }

            return plan;
        }

        private Context GearSection(Context main, ToothBevel bevel)
        {
            var center = Transform(geometry.AxisOrigin, main.Matrix);
            var tip = Transform(GearPlanner.Point(geometry, bevel, bevel.LowTip), main.Matrix);
            double dx = tip[0] - center[0], dy = tip[1] - center[1];
            double length = Math.Sqrt(dx * dx + dy * dy);
            double extent = length + ObjectGap;
            var sketch = (Sketch)main.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var a = Transform(new[] { center[0] - dx / length * extent, center[1] - dy / length * extent, 0 }, matrix);
            var b = Transform(new[] { center[0] + dx / length * extent, center[1] + dy / length * extent, 0 }, matrix);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(main.View.Name);
            main.View.FocusLocked = true;
            var cutting = ReferenceLine(a[0], a[1], 0, b[0], b[1], 0);
            cutting.Select4(false, null);
            var view = sheetDocument.CreateSectionViewAt5(sheetWidth * 0.37, sheetHeight * 0.30, 0, "А", SwApi.SectionNotAligned, null, 0) as View;
            main.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create the native diametral tooth section.");
            }

            view.RemoveAlignment();
            var section = (DrSection)view.GetSection();
            section.SetDisplayOnlySurfaceCut(false);
            view.SetDisplayMode3(false, SwApi.HiddenLinesRemoved, false, false);
            view.UseSheetScale = SwApi.IndependentViewScale;
            view.ScaleDecimal = main.View.ScaleDecimal;
            var rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
            view.Angle += Math.PI / 2 - Math.Atan2(rotation[geometry.Axis * 3 + 1], rotation[geometry.Axis * 3]);
            drawing.ForceRebuild3(false);
            var context = new Context { View = view };
            Refresh(context);
            viewContexts.Add(context);
            result.Views++;
            result.FullSections.Add(view.Name);
            return context;
        }

        private void GearBevelViews(Context main, GearPlan plan)
        {
            const int StandardDetail = 0;
            const int CircularBoundary = 1;
            var bevel = plan.Bevel;
            var section = GearSection(main, bevel);
            Overall(section, 1, "right", "thickness");
            foreach (var circle in new[] { bevel.LowFace, bevel.HighFace }.GroupBy(edge => Geometry.Key(edge.Radius)).Select(group => group.First()))
            {
                var a = GearPlanner.Point(geometry, bevel, circle);
                string caption = "<MOD-DIAM>" + Number(circle.Radius * 2) + " — межа скосів";
                LeaderCallout(section, a, "bottom", caption);
                result.Dimensions++;
                result.Measurements.Add(new { role = "tooth-bevel-boundary-diameter", valueMm = circle.Radius * 2000, valueDegrees = 0, unit = "mm", count = 1, reference = "analytic-geometry-callout", noteText = caption });
                log("DIM tooth-bevel-boundary-diameter=" + Number(circle.Radius * 2) + "; reference=conical-boundary-circle");
            }

            double radius = Math.Max(bevel.LowTip.Radius - bevel.LowFace.Radius, bevel.HighFace.Center[geometry.Axis] - bevel.LowFace.Center[geometry.Axis]) / 2 + ToothDetailMargin;
            double radial = (bevel.LowFace.Radius + bevel.LowTip.Radius) / 2;
            var center = (double[])geometry.AxisOrigin.Clone();
            for (int axis = 0; axis < 3; axis++)
            {
                center[axis] = axis == geometry.Axis ? (bevel.LowFace.Center[axis] + bevel.HighFace.Center[axis]) / 2 : geometry.AxisOrigin[axis] + bevel.RadialDirection[axis] * radial;
            }

            var at = Transform(center, section.Matrix);
            var sketch = (Sketch)section.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = Transform(at, matrix);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(section.View.Name);
            section.View.FocusLocked = true;
            var boundary = ReferenceCircle(local[0], local[1], 0, radius * section.View.ScaleDecimal * Math.Abs(matrix[12]));
            boundary.ConstructionGeometry = false;
            boundary.Layer = "-None-";
            boundary.Select4(false, null);
            var view = sheetDocument.CreateDetailViewAt3(sheetWidth * 0.75, sheetHeight * 0.40, 0, StandardDetail, ToothDetailMagnification, 1, "Б", CircularBoundary, true) as View;
            section.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create the native enlarged tooth bevel detail.");
            }

            view.RemoveAlignment();
            var detail = new Context { View = view, LocalDetail = true };
            Refresh(detail);
            var origin = Transform(geometry.AxisOrigin, detail.Matrix);
            var outer = Transform(GearPlanner.Point(geometry, bevel, bevel.LowTip), detail.Matrix);
            view.Angle += Math.PI / 2 - Math.Atan2(outer[1] - origin[1], outer[0] - origin[0]);
            drawing.ForceRebuild3(false);
            Refresh(detail);
            viewContexts.Add(detail);
            result.Views++;
            GearBevelAngle(detail, bevel);
        }

        private void GearBevelAngle(Context context, ToothBevel bevel)
        {
            var points = new[] { bevel.LowFace, bevel.LowTip, bevel.HighFace, bevel.HighTip }.Select(circle => Transform(GearPlanner.Point(geometry, bevel, circle), context.Matrix)).ToArray();
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = points.Select(point => Transform(point, matrix)).ToArray();
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(context.View.Name);
            context.View.FocusLocked = true;
            var low = ReferenceLine(local[0][0], local[0][1], 0, local[1][0], local[1][1], 0);
            var high = ReferenceLine(local[2][0], local[2][1], 0, local[3][0], local[3][1], 0);
            low.ConstructionGeometry = true;
            high.ConstructionGeometry = true;
            low.Layer = "SG_MEASUREMENT_REFERENCES";
            high.Layer = "SG_MEASUREMENT_REFERENCES";
            drawing.ClearSelection2(true);
            low.Select4(false, null);
            high.Select4(true, null);
            var at = new[] { (points[1][0] + points[3][0]) / 2, Math.Max(points[1][1], points[3][1]) + ObjectGap, 0 };
            var display = drawing.AddDimension2(at[0], at[1], 0) as DisplayDimension;
            context.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            if (display != null)
            {
                ((Annotation)display.GetAnnotation()).Layer = "-None-";
            }

            if (!Commit(display, bevel.IncludedAngle, "tooth-bevel-angle", "tooth-bevel-included-angle", 1, true, true))
            {
                throw new InvalidOperationException("The tooth bevel angle could not be measured in the native detail.");
            }
        }
    }
}
