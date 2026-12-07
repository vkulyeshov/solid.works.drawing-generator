using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private const double ReferenceArcHalfSweep = Math.PI / 6;
        private const double SectionMarkerHeight = 0.0014;
        private const double SectionMarkerLength = 0.0066;
        private const double SectionMarkerWidth = 0.0044;
        private const double ShaftSectionDimensionLane = 0.040;
        private const double SectionMarkerFrameMargin = 0.014;

        private SketchSegment ProfileReferenceArc(Context context, double[] center, double radius, double[] matrix)
        {
            var points = new[] { Math.PI / 2 - ReferenceArcHalfSweep, Math.PI / 2 + ReferenceArcHalfSweep, Math.PI / 2 }
                .Select(angle => Transform(new[] { center[0] + radius * context.View.ScaleDecimal * Math.Cos(angle), center[1] + radius * context.View.ScaleDecimal * Math.Sin(angle), 0 }, matrix)).ToArray();
            bool previous = drawing.SketchManager.AddToDB;
            try
            {
                drawing.SketchManager.AddToDB = true;
                var arc = drawing.SketchManager.Create3PointArc(points[0][0], points[0][1], 0, points[1][0], points[1][1], 0, points[2][0], points[2][1], 0) as SketchSegment;
                if (arc == null)
                {
                    throw new InvalidOperationException("Cannot create the exact partial profile reference arc.");
                }

                return arc;
            }
            finally
            {
                drawing.SketchManager.AddToDB = previous;
            }
        }

        private void NormalizeSectionHatching()
        {
            foreach (var context in viewContexts)
            {
                var hatches = (context.View.GetFaceHatches() as object[] ?? new object[0]).Cast<FaceHatch>().ToArray();
                foreach (var hatch in hatches)
                {
                    hatch.UseMaterialHatch = false;
                    hatch.HatchType = SwApi.PatternHatch;
                    hatch.Scale2 = 1;
                    hatch.Angle = 0;
                    log("HATCH " + context.View.Name + "; pattern=" + hatch.Pattern + "; factor=" + hatch.Scale2);
                }

                if (hatches.Length > 0)
                {
                    result.SectionHatching.Add(new SectionHatchingResult { View = context.View.Name, Areas = hatches.Select(hatch => hatch.Face.GetArea()).OrderBy(area => area).ToArray() });
                }
            }
        }

        private void ConfigureDimensionPresentation(LayerMgr layers)
        {
            layers.AddLayer(SwApi.DimensionLayer, "Thin grey dimensions and feature leaders", SwApi.DarkGrey, SwApi.SolidLine, SwApi.HairlineWeight);
            layers.AddLayer(SwApi.ProfileCircleLayer, "Visible theoretical profile circles", SwApi.Black, SwApi.SolidLine, SwApi.HairlineWeight);
            drawing.Extension.SetUserPreferenceInteger(SwApi.VisibleEdgeThickness, SwApi.NoPreferenceOption, SwApi.ContourLineWeight);
            drawing.Extension.SetUserPreferenceInteger(SwApi.DimensionLineThickness, SwApi.NoPreferenceOption, SwApi.HairlineWeight);
            drawing.Extension.SetUserPreferenceInteger(SwApi.DimensionExtensionThickness, SwApi.NoPreferenceOption, SwApi.HairlineWeight);
            result.DimensionPresentationVersion = 1;
            result.RadialTextOutsideViews = true;
            drawing.Extension.SetUserPreferenceDouble(SwApi.SectionArrowHeight, SwApi.NoPreferenceOption, SectionMarkerHeight);
            drawing.Extension.SetUserPreferenceDouble(SwApi.SectionArrowLength, SwApi.NoPreferenceOption, SectionMarkerLength);
            drawing.Extension.SetUserPreferenceDouble(SwApi.SectionArrowWidth, SwApi.NoPreferenceOption, SectionMarkerWidth);
        }

        private static void StyleDimensionAnnotation(Annotation annotation)
        {
            annotation.Layer = SwApi.DimensionLayer;
            annotation.LayerOverride = SwApi.NoLayerOverrides;
            annotation.UseDocDispLeader = false;
            annotation.LeaderLineStyle = SwApi.SolidLine;
            annotation.LeaderThickness = SwApi.HairlineWeight;
        }

        private static void StyleDimension(DisplayDimension display)
        {
            StyleDimensionAnnotation((Annotation)display.GetAnnotation());
            display.SetLineFontDimensionThickness(false, SwApi.HairlineWeight);
            display.SetLineFontExtensionThickness(false, SwApi.HairlineWeight);
        }

        private void DrawProfileCircle(Context context, double[] center, double radius)
        {
            var paper = Transform(center, context.Matrix);
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = Transform(paper, matrix);
            sheetDocument.ActivateView(context.View.Name);
            drawing.ClearSelection2(true);
            bool previousFocus = context.View.FocusLocked;
            context.View.FocusLocked = true;
            double sketchRadius = radius * context.View.ScaleDecimal * System.Math.Abs(matrix[12]);
            var circle = ReferenceCircle(local[0], local[1], 0, sketchRadius);
            circle.ConstructionGeometry = false;
            circle.Layer = SwApi.ProfileCircleLayer;
            circle.LayerOverride = SwApi.NoLayerOverrides;
            context.View.FocusLocked = previousFocus;
            result.ProfileCircles.Add(new VisibleProfileCircle { View = context.View.Name, SketchRadius = sketchRadius });
        }
    }
}
