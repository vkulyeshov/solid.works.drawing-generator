using System;
using System.Globalization;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class BrokenViewResult
    {
        public string View;
        public int Axis;
        public double Low, High, TrueLength;
    }

    public sealed partial class DrawingEngine
    {
        private const int HorizontalBreak = 1;
        private const int VerticalBreak = 2;
        private const int SmallZigZagBreak = 4;
        private const int DefaultBreakIntensity = 3;
        private const double LongPartThreshold = 0.500;
        private const double WideViewMargin = 0.110;
        private const double SectionPanelHeight = 0.30;
        private const double CompactSectionPanelHeight = 0.43;

        private bool LongAssembly
        {
            get
            {
                return geometry.Family == "assembly" && !geometry.AxialAssembly
                    && Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) > LongPartThreshold;
            }
        }

        private sealed class ViewBreakState
        {
            public BreakPlan Plan;
            public int PaperAxis;
            public double OutlineMargin;
        }

        private void RepeatedElementCallouts(Context context)
        {
            if (context.Break == null)
            {
                return;
            }
            foreach (var group in context.Break.Plan.Repetitions.GroupBy(pattern => pattern.Count + "|" + Geometry.Key(pattern.Pitch)))
            {
                var sample = group.First();
                string text = "Повторювані елементи: " + sample.Count + " шт.; крок " + Number(sample.Pitch) + " мм";
                if (group.Count() > 1)
                {
                    text += " (" + group.Count() + " ділянки)";
                }
                LeaderCallout(context, sample.Anchor, "top", text);
                result.Measurements.Add(new { role = "repeated-elements", count = sample.Count, runs = group.Count(),
                    valueMm = sample.Pitch * 1000, reference = "analytic-geometry-callout" });
            }
        }

        private double[] UnbrokenBounds(double[] matrix)
        {
            var corners = Enumerable.Range(0, 8).Select(index => Transform(Enumerable.Range(0, 3)
                .Select(axis => geometry.Bounds[axis + (((index >> axis) & 1) * 3)]).ToArray(), matrix)).ToArray();
            return new[] { corners.Min(point => point[0]), corners.Min(point => point[1]), corners.Max(point => point[0]), corners.Max(point => point[1]) };
        }

        private static double StandardViewScale(double fit, double limit)
        {
            double selected = SheetPlan.StandardScales.FirstOrDefault(value => value <= fit + Geometry.ToleranceMetres && value <= limit);
            if (selected <= 0)
            {
                throw new SheetCapacityException("The view is too large for the supported drawing scales.");
            }
            return selected;
        }

        private BreakPlan FindViewBreak(double[] matrix, double maximumWidth, double maximumHeight, double preferredScale)
        {
            if (manufacturing.Threads.Count > 0)
            {
                return null;
            }
            var box = UnbrokenBounds(matrix);
            int paperAxis = (box[2] - box[0]) / maximumWidth >= (box[3] - box[1]) / maximumHeight ? 0 : 1;
            int physical = Enumerable.Range(0, 3).OrderByDescending(axis => Math.Abs(matrix[axis * 3 + paperAxis])).First();
            if (Math.Abs(matrix[physical * 3 + paperAxis]) < Geometry.AxisCosine)
            {
                return null;
            }
            double available = (paperAxis == 0 ? maximumWidth : maximumHeight) - BreakPlanner.PaperGap;
            var plan = BreakPlanner.Find(geometry, physical, geometry.Extent(physical) - available / preferredScale, BreakPlanner.PaperGap / preferredScale, log);
            log("BREAK PLAN axis=" + physical + "; faces=" + geometry.BreakFaces.Count + "; required="
                + Number(geometry.Extent(physical) - available / preferredScale) + "; intervals=" + (plan == null ? 0 : plan.Ranges.Count()));
            return plan;
        }

        private ViewBreakState ApplyViewBreak(View view, BreakPlan plan, ViewBreakState parentState = null)
        {
            var matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
            int paperAxis = Math.Abs(matrix[plan.Axis * 3]) > Math.Abs(matrix[plan.Axis * 3 + 1]) ? 0 : 1;
            var first = geometry.Bounds.Take(3).ToArray();
            var last = (double[])first.Clone();
            var position = (double[])view.Position;
            var outline = (double[])view.GetOutline();
            var existing = view.GetBreakLines() as object[] ?? new object[0];
            var state = new ViewBreakState
            {
                Plan = plan,
                PaperAxis = paperAxis,
                OutlineMargin = existing.Length > 0 && parentState != null ? parentState.OutlineMargin
                    : UnbrokenBounds(matrix)[paperAxis] - outline[paperAxis]
            };
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(view.Name);
            drawing.Extension.SelectByID2(view.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);
            if (existing.Length == 0)
            {
                foreach (var range in plan.Ranges)
                {
                    first[plan.Axis] = range[0];
                    last[plan.Axis] = range[1];
                    var a = Transform(first, matrix);
                    var b = Transform(last, matrix);
                    if (view.InsertBreak3(paperAxis == 0 ? VerticalBreak : HorizontalBreak,
                        Math.Min(a[paperAxis], b[paperAxis]) - position[paperAxis],
                        Math.Max(a[paperAxis], b[paperAxis]) - position[paperAxis], SmallZigZagBreak, DefaultBreakIntensity, true) == null)
                    {
                        throw new SheetCapacityException("SolidWorks could not insert a planned view break.");
                    }
                }
            }
            view.BreakLineGap = BreakPlanner.PaperGap;
            if (!view.IsBroken())
            {
                sheetDocument.BreakView();
            }
            sheetDocument.ActivateView("");
            drawing.ForceRebuild3(false);
            if (!view.IsBroken())
            {
                throw new SheetCapacityException("SolidWorks did not apply the planned view break.");
            }
            foreach (var range in plan.Ranges)
            {
                result.BrokenViews.Add(new BrokenViewResult { View = view.Name, Axis = plan.Axis, Low = range[0],
                    High = range[1], TrueLength = geometry.Extent(plan.Axis) });
            }
            log("BREAK " + view.Name + "; axis=" + plan.Axis + "; intervals=" + plan.Ranges.Count() + "; omitted=" + Number(plan.Ranges.Sum(range => range[1] - range[0]))
                + " mm; true length=" + Number(geometry.Extent(plan.Axis)) + " mm; outline=" + string.Join(",", (double[])view.GetOutline())
                + "; inherited=" + existing.Length);
            return state;
        }

        // Labels follow the shortened silhouette; reference geometry stays at true model coordinates.
        private double[] PaperPoint(Context context, double[] modelPoint)
        {
            return FoldPaper(context, Transform(modelPoint, context.Matrix));
        }

        private double[] FoldPaper(Context context, double[] raw)
        {
            if (context.Break == null)
            {
                return raw;
            }
            var state = context.Break;
            var first = geometry.Bounds.Take(3).ToArray();
            var last = (double[])first.Clone();
            double shift = context.Bounds[state.PaperAxis] + state.OutlineMargin - UnbrokenBounds(context.Matrix)[state.PaperAxis];
            var folded = (double[])raw.Clone();
            double value = raw[state.PaperAxis];
            folded[state.PaperAxis] += shift;
            foreach (var range in state.Plan.Ranges)
            {
                first[state.Plan.Axis] = range[0];
                last[state.Plan.Axis] = range[1];
                double a = Transform(first, context.Matrix)[state.PaperAxis];
                double b = Transform(last, context.Matrix)[state.PaperAxis];
                double low = Math.Min(a, b), high = Math.Max(a, b);
                if (value >= high)
                {
                    folded[state.PaperAxis] -= high - low - BreakPlanner.PaperGap;
                }
                else if (value > low)
                {
                    folded[state.PaperAxis] -= (value - low) * (1 - BreakPlanner.PaperGap / (high - low));
                }
            }
            return folded;
        }

        private ViewBreakState FitAssemblySection(View view, double x, double y, double parentScale, ViewBreakState parentBreak)
        {
            double maximumWidth = sheetWidth - WideViewMargin;
            double maximumHeight = sheetHeight * (LongAssembly ? SectionPanelHeight : CompactSectionPanelHeight);
            view.ScaleDecimal = 1;
            var matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
            var box = UnbrokenBounds(matrix);
            double width = box[2] - box[0], height = box[3] - box[1];
            if (SheetPlan.QuarterTurnImprovesFit(width, height, maximumWidth, maximumHeight))
            {
                view.Angle += Math.PI / 2;
                result.RotatedSections.Add(view.Name);
                matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                box = UnbrokenBounds(matrix);
                width = box[2] - box[0];
                height = box[3] - box[1];
                log("SECTION rotated to fit its long axis along the sheet");
            }
            double fit = Math.Min(maximumWidth / Math.Max(Geometry.ToleranceMetres, width), maximumHeight / Math.Max(Geometry.ToleranceMetres, height));
            double minimum = Math.Min(parentScale, SheetPlan.PreferredMainScale(geometry));
            var plan = parentBreak != null ? parentBreak.Plan : fit < minimum ? FindViewBreak(matrix, maximumWidth, maximumHeight, minimum) : null;
            view.ScaleDecimal = plan == null ? StandardViewScale(fit, parentScale) : minimum;
            if (view.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
            {
                throw new SheetCapacityException("The full section needs a wider panel; no safe constant-section interval can be omitted.");
            }
            var state = plan == null ? null : ApplyViewBreak(view, plan, parentBreak);
            drawing.ForceRebuild3(false);
            var outline = (double[])view.GetOutline();
            var fitted = SheetPlan.FitViewCenter(x, y, outline, sheetWidth, sheetHeight);
            var position = (double[])view.Position;
            view.Position = new[] { position[0] + fitted[0] - (outline[0] + outline[2]) / 2, position[1] + fitted[1] - (outline[1] + outline[3]) / 2 };
            log("SECTION fitted; scale=" + view.ScaleDecimal.ToString(CultureInfo.InvariantCulture));
            return state;
        }
    }
}
