using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class VisibleProfileCircle
    {
        public string View;
        public double SketchRadius;
        public bool PartialArc;
    }

    public sealed class SectionHatchingResult
    {
        public string View;
        public double[] Areas;
    }

    public sealed class DrawingResult
    {
        public string Model, Family, Drawing, Pdf;
        public string GeneratorFingerprint = Runner.CodeFingerprint;
        public string Paper;
        public int Views, Dimensions;
        public List<string> Warnings = new List<string>();
        public List<object> Measurements = new List<object>();
        public List<StandardProduct> StandardProducts = new List<StandardProduct>();
        public List<double[]> CentreLines = new List<double[]>();
        public List<CentreLineEntity> CentreLineEntities = new List<CentreLineEntity>();
        public List<VisibleProfileCircle> ProfileCircles = new List<VisibleProfileCircle>();
        public List<string> FullSections = new List<string>();
        public List<string> RotatedSections = new List<string>();
        public List<BrokenViewResult> BrokenViews = new List<BrokenViewResult>();
        public int DimensionPresentationVersion;
        public bool EndOnlySectionMarks;
        public bool RadialTextOutsideViews;
        public List<SectionHatchingResult> SectionHatching = new List<SectionHatchingResult>();
        public List<string> TechnicalRequirements = new List<string>();
        public string MaterialSpecification;
        public int IsometricOrientationVersion;
        public int IsometricUpAxis, IsometricUpSign;
        public string IsometricOrientationFingerprint;
        public List<string> CosmeticThreadViews = new List<string>();
        public int ItemPositionStyleVersion;
        public List<string> ItemPositionNumbers = new List<string>();
        public int DimensionRowsVersion;
        public int RequirementLayoutVersion;
        public List<string> CentredDimensions = new List<string>();
        public List<ManufacturingSourceResult> ManufacturingTables = new List<ManufacturingSourceResult>();
        public List<BodyDrawingView> BodyViews = new List<BodyDrawingView>();
        public string[] SheetNames = new string[0];
        public Dictionary<string, List<double[]>> SheetCentreLines = new Dictionary<string, List<double[]>>();
        public List<WeldmentPosition> WeldmentPositions = new List<WeldmentPosition>();
    }

    public sealed partial class DrawingEngine
    {
        private const double ObjectGap = 0.010;
        private const double LanePitch = 0.008;
        private const double TextHeight = 0.0035;
        private const double MeasurementTolerance = 0.00001;
        private const double MinimumInternalSlotRun = 0.030;
        private const int VisibleEdges = 1;
        private const int MaximumScaleRetriesPerSheet = 2;
        private readonly SldWorks sw;
        private readonly Action<string> log;
        private readonly ModelNaming naming;
        private StandardProduct[] missingProducts = new StandardProduct[0];
        private ModelDoc2 drawing;
        private DrawingDoc sheetDocument;
        private PartGeometry geometry;
        private ModelDoc2 sourceModel;
        private ManufacturingData manufacturing;
        private ManufacturingData documentManufacturing;
        private string preparedSheetFormat;
        private string assemblyBomTemplate;
        private readonly Dictionary<string, double[]> exactExtrema = new Dictionary<string, double[]>();
        private DisplayDimension committedDisplay;
        private DrawingResult result;
        private double sheetWidth, sheetHeight;
        private double layoutScaleLimit = 2;
        private bool verticalPlateSide;
        private bool widePlate;
        private readonly HashSet<string> covered = new HashSet<string>();
        private readonly List<Context> viewContexts = new List<Context>();
        private readonly List<Note> layoutNotes = new List<Note>();
        private readonly HashSet<string> plannedDimensions = new HashSet<string>();
        private sealed class Reference
        {
            public object Entity;
            public double[] Model, Paper, Axis;
            public Edge Edge;
            public double Radius;
            public bool Circle, Full;
        }

        private sealed class Context
        {
            public View View;
            public bool LocalDetail;
            public bool SkipReferenceCollection;
            public ViewBreakState Break;
            public double[] Matrix, Bounds;
            public List<Reference> Points = new List<Reference>();
            public List<Reference> Circles = new List<Reference>();
            public Dictionary<string, int> Lanes = new Dictionary<string, int>();
        }

        public DrawingEngine(SldWorks application, Action<string> logger, ModelNaming modelNaming = null)
        {
            sw = application;
            log = logger;
            naming = modelNaming ?? new ModelNaming();
        }

        private static double[] Transform(double[] p, double[] m)
        {
            return new[]
            {
                (p[0] * m[0] + p[1] * m[3] + p[2] * m[6]) * m[12] + m[9],
                (p[0] * m[1] + p[1] * m[4] + p[2] * m[7]) * m[12] + m[10],
                (p[0] * m[2] + p[1] * m[5] + p[2] * m[8]) * m[12] + m[11]
            };
        }

        private static string FaceView(int axis)
        {
            return axis == 0 ? "*Right" : axis == 1 ? "*Top" : "*Front";
        }

        private static string SideView(int axis)
        {
            return axis == 2 ? "*Right" : "*Front";
        }

        private string MainFaceView()
        {
            if (geometry.FaceNormal != null && geometry.FaceNormal[geometry.Axis] < -Geometry.AxisCosine)
            {
                return geometry.Axis == 0 ? "*Left" : geometry.Axis == 1 ? "*Bottom" : "*Back";
            }

            return FaceView(geometry.Axis);
        }

        private static string Number(double metres)
        {
            return (metres * 1000).ToString("0.##", CultureInfo.GetCultureInfo("uk-UA"));
        }

        private void Warning(string text)
        {
            result.Warnings.Add(text);
            log("WARN " + text);
        }

        private void ActivateDrawing()
        {
            var current = sw.ActiveDoc as ModelDoc2;
            if (current != null && current.GetTitle() == drawing.GetTitle())
            {
                return;
            }

            int error = 0;
            var active = sw.ActivateDoc3(drawing.GetTitle(), false, 0, ref error) as ModelDoc2;
            if (active == null || active.GetTitle() != drawing.GetTitle())
            {
                throw new InvalidOperationException("Cannot activate the owned drawing: " + error);
            }
        }

        private void VerifyFrame(string stage)
        {
            var sheet = (Sheet)sheetDocument.GetCurrentSheet();
            var first = (View)sheetDocument.GetFirstView();
            var notes = first.GetNotes() as object[];
            if (notes == null || !notes.Cast<Note>().Any(note => note.GetName() == "DSTU_Designation"))
            {
                throw new InvalidOperationException("The configured title block was replaced during " + stage + ". Actual format: " + sheet.GetTemplateName());
            }

            log("FRAME " + stage + "; notes=" + notes.Length + "; format=" + sheet.GetTemplateName());
        }

        private void PrepareFrame(string output, string template)
        {
            var first = (View)sheetDocument.GetFirstView();
            var notes = first.GetNotes() as object[];
            if (notes == null || !notes.Cast<Note>().Any(note => note.GetName() == "DSTU_Designation"))
            {
                throw new InvalidOperationException("The drawing template does not contain the required DSTU title-block fields: " + template);
            }

            Directory.CreateDirectory(Path.Combine(output, "Formats"));
            preparedSheetFormat = Path.Combine(output, "Formats", Path.GetFileNameWithoutExtension(template) + ".slddrt");
            var sheet = (Sheet)sheetDocument.GetCurrentSheet();
            if (!sheet.SaveFormat(preparedSheetFormat))
            {
                throw new InvalidOperationException("Cannot save the embedded sheet format.");
            }

            var properties = (double[])sheet.GetProperties2();
            sheet.SetProperties2((int)properties[0], SwApi.CustomSheetTemplate, properties[2], properties[3], true, sheetWidth, sheetHeight, false);
            sheet.SetTemplateName(preparedSheetFormat);
            log("TEMPLATE " + template);
        }

        private void RestoreFrameIfNeeded()
        {
            var sheet = (Sheet)sheetDocument.GetCurrentSheet();
            var first = (View)sheetDocument.GetFirstView();
            var notes = first.GetNotes() as object[];
            if (notes != null && notes.Cast<Note>().Any(note => note.GetName() == "DSTU_Designation"))
            {
                return;
            }

            log("FRAME restoring configured format after SolidWorks replaced it: " + sheet.GetTemplateName());
            var properties = (double[])sheet.GetProperties2();
            if (!sheetDocument.SetupSheet5(sheet.GetName(), (int)properties[0], SwApi.CustomSheetTemplate, properties[2], properties[3], true, preparedSheetFormat, sheetWidth, sheetHeight, "Default", false))
            {
                throw new InvalidOperationException("Cannot restore the configured local sheet format.");
            }
            sheet.SetTemplateName(preparedSheetFormat);
            sheet.ReloadTemplate(false);
            TitleBlock(sourceModel);
            ActivateDrawing();
            VerifyFrame("restoration");
        }

        private SketchSegment ReferenceLine(double x1, double y1, double z1, double x2, double y2, double z2)
        {
            ActivateDrawing();
            bool previous = drawing.SketchManager.AddToDB;
            try
            {
                drawing.SketchManager.AddToDB = true;
                var line = drawing.SketchManager.CreateLine(x1, y1, z1, x2, y2, z2) as SketchSegment;
                if (line == null)
                {
                    throw new InvalidOperationException("Cannot create exact view-sketch reference line.");
                }

                return line;
            }
            finally
            {
                drawing.SketchManager.AddToDB = previous;
            }
        }

        private SketchSegment ReferenceCircle(double x, double y, double z, double radius)
        {
            ActivateDrawing();
            bool previous = drawing.SketchManager.AddToDB;
            try
            {
                drawing.SketchManager.AddToDB = true;
                var circle = drawing.SketchManager.CreateCircleByRadius(x, y, z, radius) as SketchSegment;
                if (circle == null)
                {
                    throw new InvalidOperationException("Cannot create exact view-sketch reference circle.");
                }

                return circle;
            }
            finally
            {
                drawing.SketchManager.AddToDB = previous;
            }
        }

        private Context MakeView(string orientation, double x, double y, double maximumWidth, double maximumHeight, double maximumScale, bool horizontalAxis, bool verticalAxis = false)
        {
            maximumScale = Math.Min(maximumScale, currentBodyGroup == null ? layoutScaleLimit : currentBodyProfile ? 2 : bodyDetailScaleLimit);
            log("STAGE creating view " + orientation);
            var view = geometry.Family == "assembly" && orientation == "*Isometric"
                ? AssemblyOrientation.CreateIsometric(sw, drawing, sheetDocument, sourceModel, geometry.SupportPoint != null && geometry.SupportPoint[1] > (geometry.Bounds[1] + geometry.Bounds[4]) / 2, x, y)
                : sheetDocument.CreateDrawViewFromModelView3(geometry.Path, "SG_" + orientation.TrimStart('*'), x, y, 0) as View;
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create model view: " + orientation);
            }
            if (geometry.Family == "assembly" && orientation == "*Isometric")
            {
                result.IsometricOrientationVersion = 2;
                result.IsometricUpAxis = 1;
                result.IsometricUpSign = geometry.SupportPoint != null && geometry.SupportPoint[1] > (geometry.Bounds[1] + geometry.Bounds[4]) / 2 ? -1 : 1;
                result.IsometricOrientationFingerprint = Runner.CodeFingerprint;
            }

            if (!string.Equals(Path.GetFullPath(view.GetReferencedModelName()), Path.GetFullPath(geometry.Path), StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("The created view references another model: " + view.GetReferencedModelName());
            }

            ActivateDrawing();
            if (geometry.NativeBodies != null)
            {
                view.ReferencedConfiguration = ((Configuration)sourceModel.ConfigurationManager.ActiveConfiguration).Name;
                view.Bodies = geometry.NativeBodies.Select(body => new System.Runtime.InteropServices.DispatchWrapper(body)).ToArray();
            }
            view.UseSheetScale = SwApi.IndependentViewScale;
            view.ScaleDecimal = 1;
            if (geometry.NativeBodies != null && currentBodyRight != null)
            {
                drawing.ForceRebuild3(false);
                var rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                double alongX = Enumerable.Range(0, 3).Sum(index => currentBodyRight[index] * rotation[index * 3]);
                double alongY = Enumerable.Range(0, 3).Sum(index => currentBodyRight[index] * rotation[index * 3 + 1]);
                if (Math.Sqrt(alongX * alongX + alongY * alongY) < Geometry.AxisCosine)
                {
                    throw new InvalidOperationException("The saved body camera does not contain its intended horizontal direction: " + orientation
                        + "; intended=" + string.Join(",", currentBodyRight) + "; matrix=" + string.Join(",", rotation));
                }
                view.Angle -= Math.Atan2(alongY, alongX);
                rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                if (Enumerable.Range(0, 3).Sum(index => currentBodyUp[index] * rotation[index * 3 + 1]) < 0)
                {
                    view.Angle += Math.PI;
                }
            }
            if (geometry.Family == "assembly" && orientation != "*Isometric" && geometry.SupportPoint != null
                && geometry.SupportPoint[1] > (geometry.Bounds[1] + geometry.Bounds[4]) / 2)
            {
                view.Angle += Math.PI;
            }
            view.SetDisplayMode3(false, SwApi.HiddenLinesRemoved, false, false);
            if (LongAssembly && orientation == "*Isometric")
            {
                // Keep a long isometric overview in the free horizontal strip.
                var rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                int longest = Enumerable.Range(0, 3).OrderByDescending(geometry.Extent).First();
                view.Angle -= Math.Atan2(rotation[longest * 3 + 1], rotation[longest * 3]);
                rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                if (rotation[result.IsometricUpAxis * 3 + 1] * result.IsometricUpSign < 0)
                {
                    view.Angle += Math.PI;
                }
                log("ISOMETRIC long axis aligned with the free horizontal strip");
            }
            if ((horizontalAxis || verticalAxis) && geometry.Family != "assembly")
            {
                var matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                double angle = Math.Atan2(matrix[geometry.Axis * 3 + 1], matrix[geometry.Axis * 3]);
                view.Angle += (verticalAxis ? Math.PI / 2 : 0) - angle;
            }

            if (currentBodyGroup == null && geometry.Family == "plate" && orientation != MainFaceView())
            {
                var rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                double current = Math.Atan2(rotation[geometry.Axis * 3 + 1], rotation[geometry.Axis * 3]);
                view.Angle += (verticalPlateSide ? 0 : Math.PI / 2) - current;
            }

            if (currentBodyGroup == null && geometry.Family == "solid" && orientation == MainFaceView())
            {
                var rotation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                double width = Enumerable.Range(0, 3).Sum(axis => Math.Abs(rotation[axis * 3]) * geometry.Extent(axis));
                double height = Enumerable.Range(0, 3).Sum(axis => Math.Abs(rotation[axis * 3 + 1]) * geometry.Extent(axis));
                if (height > width * 1.2)
                {
                    int longest = Enumerable.Range(0, 3).Where(axis => axis != geometry.Axis).OrderByDescending(geometry.Extent).First();
                    view.Angle += Math.PI - Math.Atan2(rotation[longest * 3 + 1], rotation[longest * 3]);
                }
            }

            var bounds = (double[])view.GetOutline();
            var projected = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
            double projectedWidth = Enumerable.Range(0, 3).Sum(axis => Math.Abs(projected[axis * 3]) * geometry.Extent(axis));
            double projectedHeight = Enumerable.Range(0, 3).Sum(axis => Math.Abs(projected[axis * 3 + 1]) * geometry.Extent(axis));
            if (currentBodyGroup == null && ((widePlate && orientation == MainFaceView()) || geometry.Family == "weldment" || (LongAssembly && orientation != "*Isometric"))
                && SheetPlan.QuarterTurnImprovesFit(projectedWidth, projectedHeight, maximumWidth, maximumHeight))
            {
                view.Angle += Math.PI / 2;
                projected = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                projectedWidth = Enumerable.Range(0, 3).Sum(axis => Math.Abs(projected[axis * 3]) * geometry.Extent(axis));
                projectedHeight = Enumerable.Range(0, 3).Sum(axis => Math.Abs(projected[axis * 3 + 1]) * geometry.Extent(axis));
            }
            double fit = Math.Min(maximumWidth / Math.Max(0.001, projectedWidth), maximumHeight / Math.Max(0.001, projectedHeight));
            if (geometry.NativeBodies != null)
            {
                projectedWidth = bounds[2] - bounds[0];
                projectedHeight = bounds[3] - bounds[1];
                fit = Math.Min(maximumWidth / Math.Max(Geometry.ToleranceMetres, projectedWidth), maximumHeight / Math.Max(Geometry.ToleranceMetres, projectedHeight));
            }
            double preferredScale = Math.Min(maximumScale, SheetPlan.PreferredMainScale(geometry));
            // Native breaks in a selected-body camera can hide the true-length dimension after saving.
            // Keep manufacturing stock views complete; the parent overview can still use native breaks.
            var breakPlan = currentBodyGroup == null && Enumerable.Range(0, 3).Max(index => geometry.Extent(index)) > LongPartThreshold
                && (geometry.Family == "plate" || geometry.Family == "solid" || geometry.Family == "weldment" || (LongAssembly && orientation != "*Isometric")) && fit < preferredScale
                ? FindViewBreak(projected, maximumWidth, maximumHeight, preferredScale) : null;
            double viewScale = breakPlan == null ? StandardViewScale(fit, maximumScale) : preferredScale;
            view.ScaleDecimal = viewScale;
            var breakState = breakPlan == null ? null : ApplyViewBreak(view, breakPlan);
            drawing.ForceRebuild3(false);
            bounds = (double[])view.GetOutline();
            var fittedCenter = SheetPlan.FitViewCenter(x, y, bounds, sheetWidth, sheetHeight);
            var position = (double[])view.Position;
            view.Position = new[]
            {
                position[0] + fittedCenter[0] - (bounds[0] + bounds[2]) / 2,
                position[1] + fittedCenter[1] - (bounds[1] + bounds[3]) / 2
            };
            var context = new Context
            {
                View = view,
                Break = breakState,
                SkipReferenceCollection = geometry.Family == "weldment" || (geometry.Family == "assembly" && orientation == "*Isometric")
            };
            Refresh(context);
            if (!SheetPlan.InsideFrame(context.Bounds, sheetWidth, sheetHeight))
            {
                throw new SheetCapacityException("The view outline overlaps the border or title block.");
            }

            result.Views++;
            viewContexts.Add(context);
            if (geometry.NativeBodies != null && currentBodyGroup != null)
            {
                if (currentBodyRegion != null)
                {
                    bodyViewRegions[view.Name] = currentBodyRegion;
                }
                result.BodyViews.Add(new BodyDrawingView { View = view.Name, Sheet = ((Sheet)sheetDocument.GetCurrentSheet()).GetName(),
                    Model = geometry.Path, Group = currentBodyGroup, Bodies = geometry.NativeBodies.Select(body => body.Name).ToArray(), Position = currentBodyPosition });
            }
            if (result.Views == 1)
            {
                var sheet = (Sheet)sheetDocument.GetCurrentSheet();
                sheet.SetScale(viewScale >= 1 ? viewScale : 1, viewScale >= 1 ? 1 : 1 / viewScale, false, false);
            }

            log("VIEW " + orientation + "; scale=" + viewScale.ToString(CultureInfo.InvariantCulture));
            return context;
        }

        private Context ProjectedView(Context parent, double x, double y, double maximumWidth, double maximumHeight)
        {
            log("STAGE native projected view");
            ActivateDrawing();
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            if (!drawing.Extension.SelectByID2(parent.View.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0))
            {
                throw new InvalidOperationException("Cannot select the parent projection.");
            }

            var view = sheetDocument.CreateUnfoldedViewAt3(x, y, 0, false) as View;
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create the native projected view.");
            }

            view.UseParentScale = true;
            view.SetDisplayMode3(false, SwApi.HiddenLinesRemoved, false, false);
            ViewBreakState breakState = null;
            if (parent.Break != null)
            {
                var orientation = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                int physical = parent.Break.Plan.Axis;
                if (Math.Max(Math.Abs(orientation[physical * 3]), Math.Abs(orientation[physical * 3 + 1])) > Geometry.AxisCosine)
                {
                    view.RemoveAlignment();
                    breakState = ApplyViewBreak(view, parent.Break.Plan, parent.Break);
                }
            }
            var matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
            double width = Enumerable.Range(0, 3).Sum(axis => Math.Abs(matrix[axis * 3]) * geometry.Extent(axis));
            double height = Enumerable.Range(0, 3).Sum(axis => Math.Abs(matrix[axis * 3 + 1]) * geometry.Extent(axis));
            var actualOutline = (double[])view.GetOutline();
            double[] freeProjection = null;
            if ((breakState == null && (width * parent.View.ScaleDecimal > maximumWidth + MeasurementTolerance || height * parent.View.ScaleDecimal > maximumHeight + MeasurementTolerance))
                || (breakState != null && (actualOutline[2] - actualOutline[0] > maximumWidth + ObjectGap || actualOutline[3] - actualOutline[1] > maximumHeight + ObjectGap)))
            {
                log("PROJECTED capacity physical=" + width + "/" + height + "; parent=" + parent.View.ScaleDecimal + "; available=" + maximumWidth + "/" + maximumHeight + "; bounds=" + string.Join(",", geometry.Bounds)
                    + "; outline=" + string.Join(",", actualOutline));
                freeProjection = SheetPlan.FindFreeBlock(sheetWidth, sheetHeight,
                    actualOutline[2] - actualOutline[0] + ObjectGap,
                    actualOutline[3] - actualOutline[1] + ObjectGap,
                    viewContexts.Select(existingContext => existingContext.Bounds).Concat(sheetObstacles), LanePitch);
                if (freeProjection == null)
                {
                    throw new SheetCapacityException("The linked projection does not fit at its parent view scale.");
                }
                x = (freeProjection[0] + freeProjection[2]) / 2;
                y = (freeProjection[1] + freeProjection[3]) / 2;
                log("PROJECTED using free sheet area; centre=" + x + "," + y);
            }

            drawing.ForceRebuild3(false);
            if (geometry.Family == "assembly" || breakState != null || freeProjection != null)
            {
                view.RemoveAlignment();
                var outline = (double[])view.GetOutline();
                var fitted = SheetPlan.FitViewCenter(x, y, outline, sheetWidth, sheetHeight);
                var position = (double[])view.Position;
                view.Position = new[] { position[0] + fitted[0] - (outline[0] + outline[2]) / 2, position[1] + fitted[1] - (outline[1] + outline[3]) / 2 };
            }
            var context = new Context
            {
                View = view,
                Break = breakState
            };
            Refresh(context);
            if (!SheetPlan.InsideFrame(context.Bounds, sheetWidth, sheetHeight))
            {
                throw new SheetCapacityException("The projected view overlaps the border or title block.");
            }

            viewContexts.Add(context);
            result.Views++;
            log("PROJECTED type=" + view.Type + "; scale=" + view.ScaleDecimal.ToString(CultureInfo.InvariantCulture));
            return context;
        }

        private void Refresh(Context context)
        {
            context.Bounds = (double[])context.View.GetOutline();
            context.Matrix = (double[])((MathTransform)context.View.ModelToViewTransform).ArrayData;
            context.Points.Clear();
            context.Circles.Clear();
            if (context.SkipReferenceCollection || geometry.Family == "assembly")
            {
                return;
            }
            var components = context.View.GetVisibleComponents() as object[];
            if (components == null)
            {
                return;
            }

            foreach (Component2 component in components)
            {
                double[] assemblyTransform = null;
                if (geometry.Family == "assembly" && component.Transform2 != null)
                {
                    assemblyTransform = (double[])((MathTransform)component.Transform2).ArrayData;
                }

                var edges = context.View.GetVisibleEntities2(component, VisibleEdges) as object[];
                if (edges == null)
                {
                    continue;
                }

                foreach (Edge edge in edges)
                {
                    foreach (Vertex vertex in geometry.Family == "assembly" ? new Vertex[0] : new[]
                    {
                        edge.GetStartVertex() as Vertex,
                        edge.GetEndVertex() as Vertex
                    }

                    )
                    {
                        if (vertex == null)
                        {
                            continue;
                        }

                        var p = (double[])vertex.GetPoint();
                        if (assemblyTransform != null)
                        {
                            p = Transform(p, assemblyTransform);
                        }

                        context.Points.Add(new Reference { Entity = vertex, Model = p, Paper = PaperPoint(context, p) });
                    }

                    var curve = edge.GetCurve() as Curve;
                    if (curve == null || !curve.IsCircle())
                    {
                        continue;
                    }

                    var parameters = (double[])curve.CircleParams;
                    var center = parameters.Take(3).ToArray();
                    var circleAxis = parameters.Skip(3).Take(3).ToArray();
                    if (assemblyTransform != null)
                    {
                        center = Transform(center, assemblyTransform);
                        circleAxis = Enumerable.Range(0, 3).Select(axis => circleAxis[0] * assemblyTransform[axis] + circleAxis[1] * assemblyTransform[axis + 3] + circleAxis[2] * assemblyTransform[axis + 6]).ToArray();
                    }

                    var a = edge.GetStartVertex() as Vertex;
                    var b = edge.GetEndVertex() as Vertex;
                    var reference = new Reference
                    {
                        Entity = edge,
                        Edge = edge,
                        Model = center,
                        Paper = PaperPoint(context, center),
                        Axis = circleAxis,
                        Radius = parameters[6],
                        Circle = true,
                        Full = a == null || b == null || Geometry.Distance((double[])a.GetPoint(), (double[])b.GetPoint()) < Geometry.ToleranceMetres
                    };
                    context.Points.Add(reference);
                    context.Circles.Add(reference);
                }
            }
        }

        private double[] Label(Context context, string side, double midpoint, bool allowOpposite = true)
        {
            int lane = context.Lanes.ContainsKey(side) ? context.Lanes[side] : 0;
            context.Lanes[side] = lane + 1;
            var b = context.Bounds;
            double offset = ObjectGap + lane * LanePitch;
            double x = side == "left" ? b[0] - offset : side == "right" ? b[2] + offset : midpoint;
            double y = side == "top" ? b[3] + offset : side == "bottom" ? b[1] - offset : midpoint;
            if (x < 0.025 || x > sheetWidth - 0.009 || y < SheetPlan.BottomLimit(sheetWidth, x + TextHeight * 3) + 0.005 || y > sheetHeight - 0.012)
            {
                if (allowOpposite)
                {
                    string opposite = side == "left" ? "right" : side == "right" ? "left" : side == "top" ? "bottom" : "top";
                    return Label(context, opposite, midpoint, false);
                }

                throw new SheetCapacityException("Dimension lane does not fit the free sheet area: " + side);
            }

            return new[]
            {
                x,
                y,
                0.0
            };
        }

        private bool Commit(DisplayDimension display, double expected, string key, string role, int count, bool derived = false, bool angular = false)
        {
            if (display == null)
            {
                Warning("Native dimension unavailable: " + role);
                return false;
            }

            var dimension = display.GetDimension2(0) as Dimension;
            if (dimension == null || Math.Abs(dimension.SystemValue - expected) > MeasurementTolerance)
            {
                double actual = dimension == null ? -1 : dimension.SystemValue;
                var annotation = (Annotation)display.GetAnnotation();
                drawing.ClearSelection2(true);
                annotation.Select3(false, null);
                drawing.EditDelete();
                Warning("Rejected wrong measurement: " + role + "; expected=" + Number(expected) + "; actual=" + Number(actual));
                return false;
            }

            display.SetPrecision3(2, 2, 2, 2);
            display.ArrowSide = SwApi.SmartArrowSide;
            display.SmartWitness = false;
            display.SetArrowHeadStyle2(false, SwApi.ClosedArrow, SwApi.ClosedArrow);
            var style = (TextFormat)drawing.GetUserPreferenceTextFormat(1);
            style.TypeFaceName = "GOST Type BU";
            style.CharHeight = TextHeight;
            ((Annotation)display.GetAnnotation()).SetTextFormat(0, false, style);
            StyleDimension(display);
            if (count > 1)
            {
                display.SetText(1, count + "× " + display.GetText(1));
            }

            covered.Add(key);
            committedDisplay = display;
            plannedDimensions.Add(display.GetNameForSelection());
            result.Dimensions++;
            result.Measurements.Add(new { role = role, valueMm = angular ? 0 : expected * 1000, valueDegrees = angular ? expected * 180 / Math.PI : 0, unit = angular ? "deg" : "mm", count = count, nativeName = display.GetNameForSelection(), reference = derived ? "geometry-derived-sketch" : "model-entity" });
            log("DIM " + role + "=" + (angular ? (expected * 180 / Math.PI).ToString("0.##", CultureInfo.GetCultureInfo("uk-UA")) + "°" : Number(expected)) + "; count=" + count);
            return true;
        }

        private bool Linear(Context context, Reference first, Reference second, int axis, string side, string role, bool maximumArcs, int count)
        {
            double expected = Math.Abs(Transform(first.Model, context.Matrix)[axis] - Transform(second.Model, context.Matrix)[axis]) / context.View.ScaleDecimal;
            if (maximumArcs)
            {
                expected += first.Radius + second.Radius;
            }

            if (expected < Geometry.ToleranceMetres)
            {
                return false;
            }

            string key = SpanKey(context, first.Model, second.Model, axis, maximumArcs);
            if (covered.Contains(key))
            {
                return true;
            }

            double midpoint = (first.Paper[axis] + second.Paper[axis]) / 2;
            var at = Label(context, side, midpoint);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            if (!context.View.SelectEntity(first.Entity, false) || !context.View.SelectEntity(second.Entity, true))
            {
                return false;
            }

            var display = (axis == 0 ? drawing.AddHorizontalDimension2(at[0], at[1], 0) : drawing.AddVerticalDimension2(at[0], at[1], 0)) as DisplayDimension;
            if (display != null)
            {
                var dimension = display.GetDimension2(0) as Dimension;
                if (dimension != null)
                {
                    dimension.SetArcEndCondition(1, maximumArcs ? SwApi.ArcMaximum : SwApi.ArcCentre);
                    dimension.SetArcEndCondition(2, maximumArcs ? SwApi.ArcMaximum : SwApi.ArcCentre);
                }
            }

            if (display == null)
            {
                log("DIM native reference unavailable; trying exact sketch reference: " + role);
                return false;
            }
            return Commit(display, expected, key, role, count);
        }

        private Reference Nearest(Context context, double[] point, bool preferCircle)
        {
            var paper = PaperPoint(context, point);
            return context.Points.Where(item => !preferCircle || item.Circle).OrderBy(item => Math.Pow(item.Paper[0] - paper[0], 2) + Math.Pow(item.Paper[1] - paper[1], 2)).FirstOrDefault();
        }

        private void Span(Context context, double[] a, double[] b, int axis, string side, string role, int count, double[] forcedLabel = null)
        {
            string key = SpanKey(context, a, b, axis, false);
            if (geometry.Family == "assembly")
            {
                key += "|" + context.View.Name;
            }
            if (covered.Contains(key))
            {
                return;
            }

            // A selected body's native endpoint dimension can disappear after rebuilding a broken view.
            // The exact sketch reference retains the true stock length across the saved break.
            if (geometry.Family == "assembly" || forcedLabel != null || (currentBodyGroup != null && context.Break != null))
            {
                DerivedLinear(context, a, b, axis, side, role, count, key, false, forcedLabel);
                return;
            }

            var first = Nearest(context, a, false);
            var second = Nearest(context, b, false);
            if (first == null || second == null)
            {
                DerivedLinear(context, a, b, axis, side, role, count, key, false);
                return;
            }

            var pa = PaperPoint(context, a);
            var pb = PaperPoint(context, b);
            if (Math.Abs(first.Paper[axis] - pa[axis]) > MeasurementTolerance * context.View.ScaleDecimal || Math.Abs(second.Paper[axis] - pb[axis]) > MeasurementTolerance * context.View.ScaleDecimal)
            {
                DerivedLinear(context, a, b, axis, side, role, count, key, false);
                return;
            }

            int lane = context.Lanes.ContainsKey(side) ? context.Lanes[side] : 0;
            if (!Linear(context, first, second, axis, side, role, false, count))
            {
                context.Lanes[side] = lane;
                DerivedLinear(context, a, b, axis, side, role, count, key, false);
            }
        }

        private string SpanKey(Context context, double[] a, double[] b, int axis, bool maximumArcs)
        {
            var direction = BodyViewFrame.Unit(Enumerable.Range(0, 3).Select(index => context.Matrix[index * 3 + axis]).ToArray());
            if (direction[Geometry.Dominant(direction)] < 0)
            {
                direction = direction.Select(value => -value).ToArray();
            }
            double first = BodyViewFrame.Dot(a, direction), second = BodyViewFrame.Dot(b, direction);
            return "span|" + string.Join(",", direction.Select(Geometry.Key)) + "|" + Geometry.Key(Math.Min(first, second))
                + "|" + Geometry.Key(Math.Max(first, second)) + "|" + (maximumArcs ? "extent" : "center");
        }

        private void Overall(Context context, int axis, string side, string role)
        {
            var direction = BodyViewFrame.Unit(Enumerable.Range(0, 3).Select(index => context.Matrix[index * 3 + axis]).ToArray());
            var first = ExactBounds.Point(sourceModel, direction, false, geometry.NativeBodies);
            var last = ExactBounds.Point(sourceModel, direction, true, geometry.NativeBodies);
            Span(context, first, last, axis, side, role, 1);
        }

        private double[] Extreme(int axis, bool maximum)
        {
            string key = axis + "|" + maximum;
            if (!exactExtrema.ContainsKey(key))
            {
                log("STAGE exact extent axis=" + axis + "; maximum=" + maximum);
                exactExtrema.Add(key, ExactBounds.Point(sourceModel, axis, maximum));
            }

            return exactExtrema[key];
        }

        private bool Diameter(Context context, Reference circle, string side, string role, int count)
        {
            string key = "diameter|" + Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = circle.Model }) + "|" + Geometry.Key(circle.Radius);
            if (covered.Contains(key))
            {
                return true;
            }

            var at = Label(context, side, side == "top" || side == "bottom" ? circle.Paper[0] : circle.Paper[1]);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            if (!context.View.SelectEntity(circle.Entity, false))
            {
                return false;
            }

            var display = drawing.AddDiameterDimension2(at[0], at[1], 0) as DisplayDimension;
            int lane = context.Lanes[side] - 1;
            if (Commit(display, circle.Radius * 2, key, role, count))
            {
                return true;
            }

            context.Lanes[side] = lane;
            return DerivedCircle(context, circle.Model, circle.Radius, side, role, count, key);
        }

        private bool DerivedCircle(Context context, double[] center, double radius, string side, string role, int count, string key, bool visibleProfile = false, bool partialArc = false, double[] forcedLabel = null)
        {
            if (covered.Contains(key))
            {
                return true;
            }

            var paper = Transform(center, context.Matrix);
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = Transform(paper, matrix);
            var labelPoint = FoldPaper(context, paper);
            var at = forcedLabel ?? Label(context, side, side == "top" || side == "bottom" ? labelPoint[0] : labelPoint[1]);
            sheetDocument.ActivateView(context.View.Name);
            drawing.ClearSelection2(true);
            bool focus = context.View.FocusLocked;
            context.View.FocusLocked = true;
            var circle = partialArc ? ProfileReferenceArc(context, paper, radius, matrix) : ReferenceCircle(local[0], local[1], 0, radius * context.View.ScaleDecimal * Math.Abs(matrix[12]));
            circle.ConstructionGeometry = !visibleProfile;
            circle.Layer = visibleProfile ? SwApi.ProfileCircleLayer : "SG_MEASUREMENT_REFERENCES";
            circle.LayerOverride = SwApi.NoLayerOverrides;
            if (visibleProfile)
            {
                result.ProfileCircles.Add(new VisibleProfileCircle { View = context.View.Name, SketchRadius = radius * context.View.ScaleDecimal * Math.Abs(matrix[12]), PartialArc = partialArc });
            }
            circle.Select4(false, null);
            var display = drawing.AddDiameterDimension2(at[0], at[1], 0) as DisplayDimension;
            context.View.FocusLocked = focus;
            if (display != null)
            {
                ((Annotation)display.GetAnnotation()).Layer = "-None-";
            }

            return Commit(display, radius * 2, key, role, count, true);
        }

        private void CircularDimensions(Context context)
        {
            string primary = Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = geometry.AxisOrigin });
            var cylinders = geometry.Cylinders.Where(c => c.Direction == geometry.Axis && Geometry.CylinderKey(c) == primary).GroupBy(c => Geometry.CylinderKey(c) + "|" + Geometry.Key(c.Radius));
            foreach (var group in cylinders.OrderByDescending(items => items.First().Radius))
            {
                var source = group.First();
                string key = "diameter|" + Geometry.CylinderKey(source) + "|" + Geometry.Key(source.Radius);
                if (covered.Contains(key))
                {
                    continue;
                }

                var thread = manufacturing.Threads.FirstOrDefault(item => item.Matches(source.Origin, source.Radius, source.Direction));
                if (thread != null)
                {
                    ThreadCallout(context, thread, 1, null);
                    covered.Add(key);
                    continue;
                }

                bool sideView = Math.Abs(context.Matrix[geometry.Axis * 3 + 2]) < 0.1;
                if (sideView)
                {
                    var center = (double[])source.Origin.Clone();
                    center[geometry.Axis] = (source.Low + source.High) / 2;
                    var first = (double[])center.Clone();
                    var second = (double[])center.Clone();
                    for (int axis = 0; axis < 3; axis++)
                    {
                        first[axis] -= context.Matrix[axis * 3 + 1] * source.Radius;
                        second[axis] += context.Matrix[axis * 3 + 1] * source.Radius;
                    }

                    if (DerivedLinear(context, first, second, 1, source.Bore ? "left" : "right", source.Bore ? "bore" : "outside-diameter", 1, key, true))
                    {
                        continue;
                    }
                }

                var circle = context.Circles.Where(item => Math.Abs(item.Radius - source.Radius) < Geometry.ToleranceMetres && Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = item.Model }) == Geometry.CylinderKey(source)).OrderByDescending(item => item.Full).FirstOrDefault();
                if (circle != null)
                {
                    Diameter(context, circle, source.Bore ? "left" : "right", source.Bore ? "bore" : "outside-diameter", 1);
                }
                else if (!sideView)
                {
                    DerivedCircle(context, source.Origin, source.Radius, source.Bore ? "left" : "right", source.Bore ? "bore" : "outside-diameter", 1, key);
                }
            }
        }

        private void MountingBore(Context context)
        {
            int direction = Enumerable.Range(0, 3).OrderByDescending(axis => Math.Abs(context.Matrix[axis * 3 + 2])).First();
            var primary = geometry.Cylinders.Where(cylinder => cylinder.Direction == direction).GroupBy(Geometry.CylinderKey).OrderByDescending(group => group.Sum(cylinder => cylinder.Area)).FirstOrDefault();
            if (primary == null)
            {
                return;
            }

            var bore = primary.Where(cylinder => cylinder.Bore).OrderBy(cylinder => cylinder.Radius).FirstOrDefault();
            if (bore == null)
            {
                return;
            }

            string key = "diameter|" + Geometry.CylinderKey(bore) + "|" + Geometry.Key(bore.Radius);
            var thread = manufacturing.Threads.FirstOrDefault(item => item.Matches(bore.Origin, bore.Radius, direction));
            if (thread != null)
            {
                ThreadCallout(context, thread, 1, null);
                covered.Add(key);
            }
            else
            {
                DerivedCircle(context, bore.Origin, bore.Radius, "right", "mounting-bore", 1, key);
            }
        }

        private bool DerivedLinear(Context context, double[] first, double[] second, int axis, string side, string role, int count, string key, bool diameter, double[] forcedLabel = null)
        {
            var a = Transform(first, context.Matrix);
            var b = Transform(second, context.Matrix);
            double expected = Math.Abs(a[axis] - b[axis]) / context.View.ScaleDecimal;
            if (expected < Geometry.ToleranceMetres)
            {
                return false;
            }

            var paperA = FoldPaper(context, a);
            var paperB = FoldPaper(context, b);
            var at = forcedLabel ?? Label(context, side, (paperA[axis] + paperB[axis]) / 2);
            var sketch = (Sketch)context.View.GetSketch();
            var transform = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var localA = Transform(a, transform);
            var localB = Transform(b, transform);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(context.View.Name);
            bool focus = context.View.FocusLocked;
            context.View.FocusLocked = true;
            var helper = ReferenceLine(localA[0], localA[1], 0, localB[0], localB[1], 0);
            helper.ConstructionGeometry = true;
            helper.Layer = "SG_MEASUREMENT_REFERENCES";
            drawing.ClearSelection2(true);
            if (!helper.Select4(false, null))
            {
                throw new InvalidOperationException("Cannot select the exact dimension reference: " + role);
            }

            int nativeAxis = Geometry.SketchAxis(transform, axis);
            var display = (nativeAxis == 0 ? drawing.AddHorizontalDimension2(at[0], at[1], 0) : drawing.AddVerticalDimension2(at[0], at[1], 0)) as DisplayDimension;
            if (display == null && helper is SketchLine)
            {
                drawing.ClearSelection2(true);
                var line = (SketchLine)helper;
                if (((SketchPoint)line.GetStartPoint2()).Select4(false, null) && ((SketchPoint)line.GetEndPoint2()).Select4(true, null))
                {
                    display = (nativeAxis == 0 ? drawing.AddHorizontalDimension2(at[0], at[1], 0) : drawing.AddVerticalDimension2(at[0], at[1], 0)) as DisplayDimension;
                }
            }
            context.View.FocusLocked = focus;
            if (display == null)
            {
                throw new InvalidOperationException("Cannot create the exact reference dimension: " + role + "; paper axis=" + axis + "; sketch axis=" + nativeAxis
                    + "; model=" + string.Join(",", first) + " / " + string.Join(",", second)
                    + "; local=" + string.Join(",", localA) + " / " + string.Join(",", localB) + "; label=" + string.Join(",", at));
            }

            if (display != null)
            {
                ((Annotation)display.GetAnnotation()).Layer = "-None-";
                if (diameter)
                {
                    display.SetText(1, "<MOD-DIAM>");
                }
            }

            return Commit(display, expected, key, role, count, true);
        }

        private void ChamferDimensions(Context context)
        {
            foreach (var group in geometry.Chamfers.GroupBy(chamfer => Geometry.Key(chamfer.Size) + "|" + Math.Round(chamfer.Angle, 4)))
            {
                var sample = group.First();
                var a = (double[])sample.Small.Center.Clone();
                var b = (double[])sample.Large.Center.Clone();
                for (int axis = 0; axis < 3; axis++)
                {
                    a[axis] += context.Matrix[axis * 3 + 1] * sample.Small.Radius;
                    b[axis] += context.Matrix[axis * 3 + 1] * sample.Large.Radius;
                }

                var foot = Enumerable.Range(0, 3).Select(axis => (a[axis] + b[axis]) / 2).ToArray();
                string key = "chamfer|" + group.Key;
                LeaderCallout(context, foot, "top", CountCaption(group.Count()) + Number(sample.Size) + "×" + (sample.Angle * 180 / Math.PI).ToString("0.##", CultureInfo.InvariantCulture) + "°");
                covered.Add(key);
                result.Dimensions++;
                result.Measurements.Add(new { role = "chamfer", valueMm = sample.Size * 1000, valueDegrees = sample.Angle * 180 / Math.PI, unit = "mm", count = group.Count(), reference = "analytic-geometry-callout" });
            }
        }

        private static string CountCaption(int count)
        {
            if (count == 1)
            {
                return "Фаска ";
            }

            return count + (count % 10 >= 2 && count % 10 <= 4 && (count % 100 < 12 || count % 100 > 14) ? " фаски " : " фасок ");
        }

        private Annotation LeaderCallout(Context context, double[] modelPoint, string side, string text)
        {
            var foot = PaperPoint(context, modelPoint);
            var at = Label(context, side, side == "top" || side == "bottom" ? foot[0] : foot[1]);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            var note = (Note)drawing.InsertNote(text);
            layoutNotes.Add(note);
            var annotation = (Annotation)note.GetAnnotation();
            StyleDimensionAnnotation(annotation);
            var font = (TextFormat)annotation.GetTextFormat(0);
            font.TypeFaceName = "GOST Type BU";
            font.CharHeight = TextHeight;
            annotation.SetTextFormat(0, false, font);
            annotation.SetPosition2(at[0], at[1], 0);
            annotation.SetLeader3(2, 0, false, false, false, false);
            if (!annotation.SetLeaderAttachmentPointAtIndex(0, foot[0], foot[1], 0))
            {
                throw new InvalidOperationException("Cannot attach the feature callout leader.");
            }

            return annotation;
        }

        private void AssemblyPartsList(Context main, ModelDoc2 model)
        {
            const int TopLevelBom = 2;
            const int TopLeftAnchor = 1;
            const int BomNumberingNone = 0;
            const int CentreText = 2;
            const double TableRowHeight = 0.008;
            const double MinimumTableBottom = 0.065;
            const string StandardProductsCaption = "Стандартні вироби";
            log("STAGE native assembly parts list");
            string template = assemblyBomTemplate ?? SolidWorksResources.RequireBomTemplate(sw.GetExecutablePath());
            string configuration = ((Configuration)model.ConfigurationManager.ActiveConfiguration).Name;
            log("BOM template=" + template + "; configuration=" + configuration + "; view=" + main.View.Name);
            var bom = main.View.InsertBomTable4(false, sheetWidth * 0.61, sheetHeight * 0.54, TopLeftAnchor, TopLevelBom, configuration, template, false, BomNumberingNone, false);
            if (bom == null)
            {
                throw new InvalidOperationException("SolidWorks could not create the native assembly parts list. Template: " + template + "; configuration: " + configuration + "; view: " + main.View.Name);
            }

            var sourceTable = (TableAnnotation)bom;
            bom.BomFeature.KeepCurrentItemNumbers = true;
            // Keep existing source-file products ahead of recovered missing products.
            // Recovery must not exchange the bearing's item number with the recovered nut's.
            var standardItemRows = new List<int>();
            int maximumDetailNumber = 0;
            for (int row = 1; row < sourceTable.RowCount; row++)
            {
                string[] paths = BomModelPaths(bom, row);
                bool originallyMissing = missingProducts.Any(product => paths.Any(path => Path.GetFileName(path).Equals(Path.GetFileName(product.Path), StringComparison.OrdinalIgnoreCase)));
                if (originallyMissing || (paths.Length > 0 && paths.All(path => !naming.HasDesignation(path))))
                {
                    standardItemRows.Add(row);
                }
                else
                {
                    int number;
                    if (int.TryParse(sourceTable.Text2[row, 0, false], out number))
                    {
                        maximumDetailNumber = Math.Max(maximumDetailNumber, number);
                    }
                }
            }

            var orderedStandardRows = standardItemRows.OrderBy(row => missingProducts.Any(product => BomModelPaths(bom, row).Any(path => Path.GetFileName(path).Equals(Path.GetFileName(product.Path), StringComparison.OrdinalIgnoreCase))))
                .ThenBy(row => sourceTable.Text2[row, 2, false], StringComparer.OrdinalIgnoreCase).ToArray();
            int temporaryNumber = maximumDetailNumber + sourceTable.RowCount * 2;
            foreach (int row in orderedStandardRows)
            {
                sourceTable.Text2[row, 0, false] = (++temporaryNumber).ToString(CultureInfo.InvariantCulture);
            }

            foreach (int row in orderedStandardRows)
            {
                sourceTable.Text2[row, 0, false] = (++maximumDetailNumber).ToString(CultureInfo.InvariantCulture);
            }

            var detailRows = new List<string[]>();
            var standardRows = new List<string[]>();
            var unavailableRows = new List<string>();
            var listedMissing = new HashSet<StandardProduct>();
            int maximumItemNumber = 0;
            for (int row = 1; row < sourceTable.RowCount; row++)
            {
                string[] cells = Enumerable.Range(0, 4).Select(column => sourceTable.Text2[row, column, false]).ToArray();
                int itemNumber;
                if (int.TryParse(cells[0], out itemNumber))
                {
                    maximumItemNumber = Math.Max(maximumItemNumber, itemNumber);
                }

                string[] paths = BomModelPaths(bom, row);
                foreach (var source in manufacturingSources.Where(source => paths.Any(path => Path.GetFileName(path).Equals(Path.GetFileName(source.Data.Model), StringComparison.OrdinalIgnoreCase))))
                {
                    source.ParentPosition = cells[0];
                }
                var unavailable = missingProducts.FirstOrDefault(product => paths.Any(path => Path.GetFileName(path).Equals(Path.GetFileName(product.Path), StringComparison.OrdinalIgnoreCase)));
                bool standard = unavailable != null || (paths.Length > 0 && paths.All(path => !naming.HasDesignation(path)));
                if (standard)
                {
                    string path = paths[0];
                    int quantity;
                    if (!int.TryParse(cells[3], out quantity) || quantity < 1)
                    {
                        throw new InvalidOperationException("Cannot read the standard product quantity: " + path);
                    }

                    if (unavailable != null)
                    {
                        listedMissing.Add(unavailable);
                        unavailable.ItemNumber = int.Parse(cells[0], CultureInfo.InvariantCulture);
                        result.StandardProducts.Add(unavailable);
                        cells[3] = unavailable.Quantity.ToString(CultureInfo.InvariantCulture);
                        if (!unavailable.CachedGeometry)
                        {
                            unavailableRows.Add(cells[0]);
                        }
                    }
                    else
                    {
                        result.StandardProducts.Add(new StandardProduct
                        {
                            Name = Path.GetFileNameWithoutExtension(path),
                            Path = path,
                            Configuration = configuration,
                            Quantity = quantity,
                            ItemNumber = int.Parse(cells[0], CultureInfo.InvariantCulture),
                            Missing = false
                        });
                    }
                    log("STANDARD available: " + Path.GetFileName(path) + "; quantity=" + quantity);
                    cells[1] = "";
                    cells[2] = Path.GetFileNameWithoutExtension(path);
                    standardRows.Add(cells);
                }
                else
                {
                    detailRows.Add(cells);
                }
            }

            foreach (var product in missingProducts.Where(product => !listedMissing.Contains(product)))
            {
                product.ItemNumber = maximumItemNumber + 1;
                standardRows.Add(new[] { (++maximumItemNumber).ToString(CultureInfo.InvariantCulture), "", product.Name, product.Quantity.ToString(CultureInfo.InvariantCulture) });
                if (!product.CachedGeometry)
                {
                    unavailableRows.Add(maximumItemNumber.ToString(CultureInfo.InvariantCulture));
                }
                result.StandardProducts.Add(product);
                log("STANDARD missing: " + product.Name + "; quantity=" + product.Quantity);
            }

            // Keep the native BOM as the authoritative source of balloon item numbers.
            // A native general table presents the grouped snapshot without BOM rebuild reordering.
            const string BomDataLayer = "SG_BOM_DATA";
            var layers = (LayerMgr)drawing.GetLayerManager();
            layers.AddLayer(BomDataLayer, "Native BOM data for component balloon links", SwApi.Black, SwApi.SolidLine, SwApi.ThinLine);
            var dataLayer = (Layer)layers.GetLayer(BomDataLayer);
            dataLayer.Visible = false;
            dataLayer.Printable = false;
            ((Annotation)sourceTable.GetAnnotation()).Layer = BomDataLayer;
            var rows = PartsListOrder.ByPosition(detailRows).ToList();
            int sectionRow = -1;
            if (standardRows.Count > 0)
            {
                sectionRow = rows.Count + 1;
                rows.Add(new[] { "", StandardProductsCaption, "", "" });
                rows.AddRange(standardRows.OrderBy(cells => int.Parse(cells[0], CultureInfo.InvariantCulture)));
            }

            double tableTop = Math.Max(sheetHeight * 0.54, MinimumTableBottom + (rows.Count + 1) * TableRowHeight);
            if (tableTop > sheetHeight * 0.66)
            {
                throw new SheetCapacityException("The parts list does not fit above the title block.");
            }

            sheetDocument.ActivateView("");
            var table = sheetDocument.InsertTableAnnotation2(false, sheetWidth * 0.61, tableTop, TopLeftAnchor, "", rows.Count + 1, 4);
            if (table == null)
            {
                throw new InvalidOperationException("Cannot create the grouped assembly parts table.");
            }

            for (int row = 0; row < rows.Count; row++)
            {
                for (int column = 0; column < 4; column++)
                {
                    table.Text2[row + 1, column, false] = rows[row][column];
                }
            }

            if (sectionRow >= 0)
            {
                table.MergeCells(sectionRow, 1, sectionRow, 2);
                table.CellTextHorizontalJustification[sectionRow, 1] = CentreText;
            }

            var font = (TextFormat)table.GetTextFormat();
            font.TypeFaceName = "GOST Type BU";
            font.CharHeight = TextHeight;
            table.SetTextFormat(false, font);
            string[] captions =
            {
                "Поз.",
                "Позначення",
                "Найменування",
                "Кільк."
            };
            double[] widths =
            {
                0.012,
                0.048,
                0.065,
                0.015
            };
            for (int column = 0; column < Math.Min(table.ColumnCount, captions.Length); column++)
            {
                table.Text2[0, column, false ] = captions[column];
                table.SetColumnWidth(column, widths[column], 0);
            }

            for (int row = 0; row < table.RowCount; row++)
            {
                table.SetRowHeight(row, TableRowHeight, 0);
            }

            if (unavailableRows.Count > 0)
            {
                drawing.ClearSelection2(true);
                sheetDocument.ActivateView("");
                string caption = "Поз. " + string.Join(", ", unavailableRows) + ": моделі відсутні, на видах не показані.";
                var note = (Note)drawing.InsertNote(caption);
                var annotation = (Annotation)note.GetAnnotation();
                var noteFont = (TextFormat)annotation.GetTextFormat(0);
                noteFont.TypeFaceName = "GOST Type BU";
                noteFont.CharHeight = TextHeight;
                annotation.SetTextFormat(0, false, noteFont);
                annotation.SetPosition2(sheetWidth * 0.61, tableTop + TableRowHeight, 0);
                layoutNotes.Add(note);
            }

            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            drawing.Extension.SelectByID2(main.View.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);
            var options = ItemPositionOptions(sheetDocument, true);
            var balloons = sheetDocument.AutoBalloon5(options) as object[];
            if (balloons == null || balloons.Length == 0)
            {
                Warning("No native component balloons were created.");
            }
            else
            {
                log("BOM rows=" + (table.RowCount - 1) + "; balloons=" + balloons.Length);
                foreach (var balloon in balloons)
                {
                    var note = balloon as Note;
                    if (note != null)
                    {
                        StyleItemPosition(note);
                        layoutNotes.Add(note);
                    }
                }
                var ordered = balloons.OfType<Note>().OrderBy(note => ((double[])((Annotation)note.GetAnnotation()).GetPosition())[0]).ToArray();
                double left = Math.Max(0.032, main.Bounds[0] - ObjectGap);
                double right = Math.Min(sheetWidth * 0.56, main.Bounds[2] + ObjectGap);
                for (int index = 0; index < ordered.Length; index++)
                {
                    ((Annotation)ordered[index].GetAnnotation()).SetPosition2(left + (right - left) * index / Math.Max(1, ordered.Length - 1), sheetHeight - 0.016, 0);
                }
            }
            SupplementItemPositions(main, options, (balloons ?? new object[0]).OfType<Note>());
            result.ItemPositionStyleVersion = 1;

            drawing.ClearSelection2(true);
        }

        private static string[] BomModelPaths(BomTableAnnotation bom, int row)
        {
            string itemNumber, partNumber;
            var paths = bom.GetModelPathNames(row, out itemNumber, out partNumber) as Array;
            if (paths == null)
            {
                return new string[0];
            }

            return paths.Cast<object>().Select(Convert.ToString).Where(path => !string.IsNullOrWhiteSpace(path)).ToArray();
        }

        private void HoleDimensions(Context context)
        {
            var holes = geometry.Boundaries.Where(loop => !loop.Outer && loop.Edges.Count == 1 && loop.Edges[0].FullCircle).Select(loop => loop.Edges[0]).Where(edge => geometry.Family == "plate" || Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = edge.Center }) != Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = geometry.AxisOrigin })).ToArray();
            foreach (var group in holes.GroupBy(edge => Geometry.Key(edge.Radius) + "|" + (manufacturing.Threads.FirstOrDefault(item => item.Matches(edge.Center, edge.Radius, geometry.Axis)) ?? new ThreadSpecification()).Caption))
            {
                var members = group.ToArray();
                var references = members.Select(edge => context.Circles.Where(item => Math.Abs(item.Radius - edge.Radius) < Geometry.ToleranceMetres).OrderBy(item => Geometry.Distance(Transform(edge.Center, context.Matrix), item.Paper)).FirstOrDefault()).Where(item => item != null).ToArray();
                if (references.Length == 0)
                {
                    continue;
                }

                var chosen = references.OrderByDescending(item => item.Paper[0] + item.Paper[1]).First();
                var thread = manufacturing.Threads.FirstOrDefault(item => item.Matches(members[0].Center, members[0].Radius, geometry.Axis));
                if (thread != null)
                {
                    var attachment = chosen.Model.Select((coordinate, axis) => coordinate + chosen.Radius * context.Matrix[axis * 3]).ToArray();
                    ThreadCallout(context, thread, members.Length, attachment);
                }
                else
                {
                    Diameter(context, chosen, "right", "hole-diameter", members.Length);
                }
                if (members.Length >= 3)
                {
                    double[] center = new double[3];
                    foreach (var member in members)
                    {
                        for (int axis = 0; axis < 3; axis++)
                        {
                            center[axis] += member.Center[axis] / members.Length;
                        }
                    }

                    double radius = Geometry.Distance(center, members[0].Center);
                    if (members.All(member => Math.Abs(Geometry.Distance(center, member.Center) - radius) < Geometry.ToleranceMetres))
                    {
                        var planeAxes = Enumerable.Range(0, 3).Where(axis => axis != geometry.Axis).ToArray();
                        var angles = members.Select(member => Math.Atan2(member.Center[planeAxes[1]] - center[planeAxes[1]], member.Center[planeAxes[0]] - center[planeAxes[0]])).OrderBy(angle => angle).ToArray();
                        double pitch = 2 * Math.PI / members.Length;
                        bool regular = Enumerable.Range(0, angles.Length).All(index => Math.Abs((index == angles.Length - 1 ? angles[0] + 2 * Math.PI : angles[index + 1]) - angles[index] - pitch) < 0.0001);
                        PitchCircle(context, center, radius, members.Length, regular);
                        if (regular)
                        {
                            continue;
                        }
                    }
                }

                if (references.Length > 1)
                {
                    int axis = references.Max(p => p.Paper[0]) - references.Min(p => p.Paper[0]) >= references.Max(p => p.Paper[1]) - references.Min(p => p.Paper[1]) ? 0 : 1;
                    Linear(context, references.OrderBy(p => p.Paper[axis]).First(), references.OrderBy(p => p.Paper[axis]).Last(), axis, axis == 0 ? "bottom" : "left", "hole-pitch", false, 1);
                }
                else
                {
                    var point = references[0];
                    for (int axis = 0; axis < 2; axis++)
                    {
                        double center = (context.Bounds[axis] + context.Bounds[axis + 2]) / 2;
                        if (Math.Abs(point.Paper[axis] - center) < Geometry.ToleranceMetres * context.View.ScaleDecimal)
                        {
                            continue;
                        }

                        var datum = context.Points.OrderBy(p => p.Paper[axis]).First();
                        Linear(context, datum, point, axis, axis == 0 ? "bottom" : "left", "hole-location", false, 1);
                    }
                }
            }
        }

        private void PitchCircle(Context context, double[] center, double radius, int count, bool regular, string caption = null, double[] forcedLabel = null)
        {
            string key = "pitch|" + Geometry.Key(radius) + "|" + count;
            if (covered.Contains(key))
            {
                return;
            }

            bool dimension = DerivedCircle(context, center, radius, "top", "pitch-circle", 1, key, false, false, forcedLabel);
            if (dimension)
            {
                // The hole callout already gives the count; keep the pitch leader short.
                committedDisplay.SetText(SwApi.DimensionSuffix, caption ?? "");
            }

            var paper = Transform(center, context.Matrix);
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = Transform(paper, matrix);
            sheetDocument.ActivateView(context.View.Name);
            bool focus = context.View.FocusLocked;
            context.View.FocusLocked = true;
            drawing.ClearSelection2(true);
            var circle = ReferenceCircle(local[0], local[1], 0, radius * context.View.ScaleDecimal * Math.Abs(matrix[12]));
            circle.ConstructionGeometry = true;
            circle.Layer = "SG_CENTRE_LINES";
            context.View.FocusLocked = focus;
        }

        private void ProfileDimensions(Context context)
        {
            foreach (var span in ProfilePlanner.Build(geometry, context.Matrix))
            {
                if (span.Internal && span.AvailableRun * context.View.ScaleDecimal >= MinimumInternalSlotRun)
                {
                    var a = Transform(span.A, context.Matrix);
                    var b = Transform(span.B, context.Matrix);
                    double opening = Math.Abs(a[span.Axis] - b[span.Axis]);
                    if (opening >= 0.009)
                    {
                        var at = new[]
                        {
                            (a[0] + b[0]) / 2 + (span.Axis == 1 ? 0.006 : 0),
                            (a[1] + b[1]) / 2 + (span.Axis == 0 ? 0.006 : 0),
                            0.0
                        };
                        if (DerivedLinear(context, span.A, span.B, span.Axis, span.Axis == 0 ? "bottom" : "right", span.Role, span.Count, "slot-width|" + Geometry.Key(opening / context.View.ScaleDecimal), false, at))
                        {
                            committedDisplay.SetText(1, "");
                            if (span.Count > 1)
                            {
                                committedDisplay.SetText(4, span.Count + " пази");
                            }
                        }

                        continue;
                    }
                }

                if (span.MaximumArcs)
                {
                    var a = Nearest(context, span.A, true);
                    var b = Nearest(context, span.B, true);
                    if (a != null && b != null)
                    {
                        var middle = Transform(Enumerable.Range(0, 3).Select(axis => (span.A[axis] + span.B[axis]) / 2).ToArray(), context.Matrix);
                        string side = span.Axis == 0 ? (middle[1] < (context.Bounds[1] + context.Bounds[3]) / 2 ? "bottom" : "top") : (middle[0] < (context.Bounds[0] + context.Bounds[2]) / 2 ? "left" : "right");
                        int lane = context.Lanes.ContainsKey(side) ? context.Lanes[side] : 0;
                        if (!Linear(context, a, b, span.Axis, side, span.Role, true, span.Count))
                        {
                            context.Lanes[side] = lane;
                            var first = (double[])span.A.Clone();
                            var second = (double[])span.B.Clone();
                            double direction = Transform(first, context.Matrix)[span.Axis] < Transform(second, context.Matrix)[span.Axis] ? -1 : 1;
                            for (int index = 0; index < 3; index++)
                            {
                                first[index] += direction * a.Radius * context.Matrix[index * 3 + span.Axis];
                                second[index] -= direction * b.Radius * context.Matrix[index * 3 + span.Axis];
                            }

                            DerivedLinear(context, first, second, span.Axis, side, span.Role, span.Count, "slot-extent|" + Geometry.Key(Geometry.Distance(first, second)), false);
                        }
                    }
                }
                else
                {
                    var a = Transform(span.A, context.Matrix);
                    var b = Transform(span.B, context.Matrix);
                    string side = span.Axis == 0 ? "bottom" : "right";
                    if (span.Axis == 0 && (a[1] + b[1]) / 2 > (context.Bounds[1] + context.Bounds[3]) / 2)
                    {
                        side = "top";
                    }

                    Span(context, span.A, span.B, span.Axis, side, span.Role, span.Count);
                }
            }

            VirtualSharpMarkers(context);
            foreach (var group in ProfilePlanner.InclinedEdges(geometry, context.Matrix).GroupBy(edge =>
            {
                var a = ProjectDirection(edge.A, edge.B, context.Matrix);
                return Math.Round(Math.Atan2(Math.Min(Math.Abs(a[0]), Math.Abs(a[1])), Math.Max(Math.Abs(a[0]), Math.Abs(a[1]))), 6);
            }))
            {
                InclinedAngle(context, group.First(), group.Count(), group.Key);
            }

            HoleDimensions(context);
            Overall(context, 0, "top", "overall-width");
            foreach (var group in geometry.Boundaries.Where(loop => !ProfilePlanner.Slot(loop)).SelectMany(loop => loop.Edges).Where(edge => edge.Kind == "circle" && !edge.FullCircle).GroupBy(edge => Geometry.Key(edge.Radius)))
            {
                var sample = group.First();
                var arc = context.Circles.Where(circle => Math.Abs(circle.Radius - sample.Radius) < Geometry.ToleranceMetres).FirstOrDefault();
                if (arc == null)
                {
                    continue;
                }

                var at = Label(context, "left", arc.Paper[1]);
                drawing.ClearSelection2(true);
                sheetDocument.ActivateView("");
                if (context.View.SelectEntity(arc.Entity, false))
                {
                    Commit(drawing.AddRadialDimension2(at[0], at[1], 0) as DisplayDimension, sample.Radius, "radius|" + Geometry.Key(sample.Radius), "corner-radius", group.Count());
                }
            }
        }

        private static double[] ProjectDirection(double[] first, double[] second, double[] matrix)
        {
            var a = Transform(first, matrix);
            var b = Transform(second, matrix);
            return new[]
            {
                b[0] - a[0],
                b[1] - a[1]
            };
        }

        private void InclinedAngle(Context context, EdgeGeometry edge, int count, double expected, int? referenceAxis = null)
        {
            string key = "angle|" + Math.Round(expected, 6);
            if (covered.Contains(key))
            {
                return;
            }

            var a = Transform(edge.A, context.Matrix);
            var b = Transform(edge.B, context.Matrix);
            int principal = referenceAxis ?? (Math.Abs(b[0] - a[0]) > Math.Abs(b[1] - a[1]) ? 0 : 1);
            if (a[principal] > b[principal])
            {
                var swap = a;
                a = b;
                b = swap;
            }

            var end = (double[])a.Clone();
            end[principal] += 0.020;
            var sketch = (Sketch)context.View.GetSketch();
            var transform = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var p = Transform(a, transform);
            var q = Transform(b, transform);
            var r = Transform(end, transform);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(context.View.Name);
            context.View.FocusLocked = true;
            var first = ReferenceLine(p[0], p[1], 0, q[0], q[1], 0);
            var second = ReferenceLine(p[0], p[1], 0, r[0], r[1], 0);
            first.ConstructionGeometry = true;
            second.ConstructionGeometry = true;
            first.Layer = "SG_MEASUREMENT_REFERENCES";
            second.Layer = "SG_MEASUREMENT_REFERENCES";
            drawing.ClearSelection2(true);
            first.Select4(false, null);
            second.Select4(true, null);
            string side = principal == 1 ? "top" : "right";
            var foldedA = FoldPaper(context, a);
            var foldedB = FoldPaper(context, b);
            var at = Label(context, side, (foldedA[1 - principal] + foldedB[1 - principal]) / 2);
            double edgeLength = Math.Sqrt(Math.Pow(b[0] - a[0], 2) + Math.Pow(b[1] - a[1], 2));
            var sector = new[] { a[0] + ObjectGap * ((b[0] - a[0]) / edgeLength + (principal == 0 ? 1 : 0)),
                a[1] + ObjectGap * ((b[1] - a[1]) / edgeLength + (principal == 1 ? 1 : 0)), 0.0 };
            var display = drawing.AddDimension2(sector[0], sector[1], 0) as DisplayDimension;
            context.View.FocusLocked = false;
            if (display != null)
            {
                ((Annotation)display.GetAnnotation()).Layer = "-None-";
            }

            if (Commit(display, expected, key, "incline-angle", count, true, true))
            {
                ((Annotation)display.GetAnnotation()).SetPosition2(at[0], at[1], 0);
                display.SetText(1, "");
                if (count > 1)
                {
                    display.SetText(2, " (" + count + " місця)");
                }
            }
        }

        private void ShaftStations(Context context)
        {
            string primary = Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = geometry.AxisOrigin });
            var visible = context.Circles.Where(circle => Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = circle.Model }) == primary).ToArray();
            if (visible.Length < 2)
            {
                return;
            }

            var stations = geometry.Planes.Where(plane => Math.Abs(plane.Normal[geometry.Axis]) > Geometry.AxisCosine).Select(plane => plane.Origin[geometry.Axis]).Distinct().OrderBy(value => value).ToArray();
            var first = visible.OrderBy(point => point.Paper[0]).First();
            var last = visible.OrderBy(point => point.Paper[0]).Last();
            double length = Math.Abs(last.Model[geometry.Axis] - first.Model[geometry.Axis]);
            double previous = first.Model[geometry.Axis];
            foreach (double station in stations.OrderBy(value => Math.Abs(value - first.Model[geometry.Axis])))
            {
                double distance = Math.Abs(station - first.Model[geometry.Axis]);
                if (distance < 0.005 || distance >= length - Geometry.ToleranceMetres || Math.Abs(station - previous) < 0.003 - Geometry.ToleranceMetres)
                {
                    continue;
                }

                var point = (double[])geometry.AxisOrigin.Clone();
                point[geometry.Axis] = station;
                var datum = distance > length / 2 ? last : first;
                Span(context, datum.Model, point, 0, distance > length / 2 ? "top" : "bottom", "shoulder-location", 1);
                previous = station;
            }
        }

        private void ShaftSections(Context main)
        {
            var sections = AxialSections.Build(geometry);
            string[] letters =
            {
                "А",
                "Б",
                "В",
                "Г",
                "Д"
            };
            for (int index = 0; index < sections.Count; index++)
            {
                var source = sections[index];
                var station = (double[])geometry.AxisOrigin.Clone();
                station[geometry.Axis] = source.Station;
                var center = Transform(station, main.Matrix);
                var sketch = (Sketch)main.View.GetSketch();
                var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
                var a = Transform(new[] { center[0], Math.Max(SectionMarkerFrameMargin, main.Bounds[1] - ShaftSectionDimensionLane), 0 }, matrix);
                var b = Transform(new[] { center[0], Math.Min(sheetHeight - SectionMarkerFrameMargin, main.Bounds[3] + ShaftSectionDimensionLane), 0 }, matrix);
                drawing.ClearSelection2(true);
                sheetDocument.ActivateView(main.View.Name);
                main.View.FocusLocked = true;
                var cutting = ReferenceLine(a[0], a[1], 0, b[0], b[1], 0);
                cutting.Select4(false, null);
                const int NotAligned = 1;
                const int DisplayOnlyCutFaces = 32;
                double x = sheetWidth * (index == 0 ? 0.25 : 0.53), y = sheetHeight * 0.35;
                var view = sheetDocument.CreateSectionViewAt5(x, y, 0, letters[index], NotAligned | DisplayOnlyCutFaces, null, 0) as View;
                main.View.FocusLocked = false;
                sheetDocument.ActivateView("");
                if (view == null)
                {
                    throw new InvalidOperationException("Cannot create the native shaft section " + letters[index] + ".");
                }

                view.RemoveAlignment();
                view.UseSheetScale = SwApi.IndependentViewScale;
                view.ScaleDecimal = main.View.ScaleDecimal;
                drawing.ForceRebuild3(false);
                var context = new Context
                {
                    View = view
                };
                Refresh(context);
                viewContexts.Add(context);
                result.Views++;
                var pa = Transform(source.A, context.Matrix);
                var pb = Transform(source.B, context.Matrix);
                int axis = Math.Abs(pa[0] - pb[0]) > Math.Abs(pa[1] - pb[1]) ? 0 : 1;
                Span(context, source.A, source.B, axis, axis == 0 ? "bottom" : "right", "section-across-flats", source.Faces / 2);
                log("SECTION " + letters[index] + "; station=" + Number(source.Station) + "; width=" + Number(source.Width));
            }
            var details = sections.Where(item => item.Length < geometry.Extent(geometry.Axis) / 2).ToArray();
            for (int index = 0; index < details.Length; index++)
            {
                ShaftFlatDetail(main, details[index], letters[Math.Min(sections.Count + index, letters.Length - 1)], index, details.Length);
            }
        }

        private void VirtualSharpMarkers(Context context)
        {
            var spans = ProfilePlanner.Build(geometry, context.Matrix);
            var corners = ProfilePlanner.Corners(geometry, context.Matrix);
            var selected = spans.SelectMany(span => new[] { span.A, span.B }).ToList();
            selected.AddRange(ProfilePlanner.InclinedEdges(geometry, context.Matrix).SelectMany(edge => new[] { edge.A, edge.B }));
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            sheetDocument.ActivateView(context.View.Name);
            context.View.FocusLocked = true;
            foreach (var corner in corners.Where(corner => selected.Any(point => Geometry.Distance(point, corner.Point) < Geometry.ToleranceMetres)))
            {
                var tip = Transform(Transform(corner.Point, context.Matrix), matrix);
                foreach (var foot in new[]
                {
                    corner.FirstFoot,
                    corner.SecondFoot
                }

                )
                {
                    var start = Transform(Transform(foot, context.Matrix), matrix);
                    if (Geometry.Distance(start, tip) < Geometry.ToleranceMetres)
                    {
                        continue;
                    }

                    var line = ReferenceLine(start[0], start[1], 0, tip[0], tip[1], 0);
                    line.Layer = "SG_VIRTUAL_SHARPS";
                }
            }

            context.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            foreach (var group in corners.Where(corner => corner.Chamfer).GroupBy(corner => Geometry.Key(corner.Size)))
            {
                var sample = group.First();
                var foot = Enumerable.Range(0, 3).Select(axis => (sample.FirstFoot[axis] + sample.SecondFoot[axis]) / 2).ToArray();
                var paper = Transform(foot, context.Matrix);
                string side = paper[1] < (context.Bounds[1] + context.Bounds[3]) / 2 ? "bottom" : "top";
                LeaderCallout(context, foot, side, CountCaption(group.Count()) + Number(sample.Size) + "×45°");
                result.Dimensions++;
                result.Measurements.Add(new { role = "chamfer", valueMm = sample.Size * 1000, valueDegrees = 45.0, unit = "mm", count = group.Count(), reference = "analytic-geometry-callout" });
            }
        }

        private void GuideLine(Context context, double[] start, double[] end, string layer)
        {
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var a = Transform(start, matrix);
            var b = Transform(end, matrix);
            sheetDocument.ActivateView(context.View.Name);
            context.View.FocusLocked = true;
            var line = ReferenceLine(a[0], a[1], 0, b[0], b[1], 0);
            line.Layer = layer;
            if (layer == "SG_CENTRE_LINES")
            {
                result.CentreLines.Add(new[] { start[0], start[1], end[0], end[1] });
                result.CentreLineEntities.Add(new CentreLineEntity { View = context.View.Name, Start = new[] { a[0], a[1], 0 }, End = new[] { b[0], b[1], 0 } });
            }
            context.View.FocusLocked = false;
            sheetDocument.ActivateView("");
        }

        private void Centerlines(Context context)
        {
            if (geometry.Family == "assembly")
            {
                AssemblySlotAxes(context);
                return;
            }
            if (context.LocalDetail || geometry.Family == "solid")
            {
                return;
            }

            var bounds = context.Bounds;
            if (geometry.Family == "plate" && Math.Abs(context.Matrix[geometry.Axis * 3 + 2]) > Geometry.AxisCosine)
            {
                foreach (var symmetry in ProfilePlanner.SymmetryAxes(geometry, context.Matrix))
                {
                    int axis = (int)symmetry[0];
                    double coordinate = symmetry[1] * context.Matrix[12] + context.Matrix[axis + 9];
                    var a = axis == 0 ? new[] { coordinate, bounds[1] - 0.003, 0 } : new[] { bounds[0] - 0.003, coordinate, 0 };
                    var b = axis == 0 ? new[] { coordinate, bounds[3] + 0.003, 0 } : new[] { bounds[2] + 0.003, coordinate, 0 };
                    GuideLine(context, a, b, "SG_CENTRE_LINES");
                }
                foreach (var loop in geometry.Boundaries.Where(ProfilePlanner.Slot))
                {
                    var arcs = loop.Edges.Where(edge => edge.Kind == "circle").ToArray();
                    var a = Transform(arcs[0].Center, context.Matrix);
                    var b = Transform(arcs[1].Center, context.Matrix);
                    double length = Math.Sqrt((a[0] - b[0]) * (a[0] - b[0]) + (a[1] - b[1]) * (a[1] - b[1]));
                    double extension = arcs[0].Radius * context.View.ScaleDecimal + 0.003;
                    var first = new[] { a[0] + (a[0] - b[0]) / length * extension, a[1] + (a[1] - b[1]) / length * extension, 0 };
                    var last = new[] { b[0] + (b[0] - a[0]) / length * extension, b[1] + (b[1] - a[1]) / length * extension, 0 };
                    GuideLine(context, first, last, "SG_CENTRE_LINES");
                }
            }
            if (geometry.Family != "plate")
            {
                var point = Transform(geometry.AxisOrigin, context.Matrix);
                if (Math.Abs(context.Matrix[geometry.Axis * 3 + 2]) > Geometry.AxisCosine)
                {
                    GuideLine(context, new[] { bounds[0] - 0.003, point[1], 0 }, new[] { bounds[2] + 0.003, point[1], 0 }, "SG_CENTRE_LINES");
                    GuideLine(context, new[] { point[0], bounds[1] - 0.003, 0 }, new[] { point[0], bounds[3] + 0.003, 0 }, "SG_CENTRE_LINES");
                }
                else
                {
                    var axis = PresentationGeometry.AxisLine(bounds, point, new[] { context.Matrix[geometry.Axis * 3], context.Matrix[geometry.Axis * 3 + 1] });
                    if (axis != null)
                    {
                        GuideLine(context, new[] { axis[0], axis[1], 0 }, new[] { axis[2], axis[3], 0 }, "SG_CENTRE_LINES");
                    }
                }
            }

            foreach (var loop in geometry.Boundaries.Where(loop => !loop.Outer && loop.Edges.Count == 1 && loop.Edges[0].FullCircle))
            {
                var edge = loop.Edges[0];
                var point = Transform(edge.Center, context.Matrix);
                double radius = edge.Radius * context.View.ScaleDecimal + 0.002;
                if (Math.Abs(context.Matrix[geometry.Axis * 3 + 2]) < Geometry.AxisCosine)
                {
                    continue;
                }

                GuideLine(context, new[] { point[0] - radius, point[1], 0 }, new[] { point[0] + radius, point[1], 0 }, "SG_CENTRE_LINES");
                GuideLine(context, new[] { point[0], point[1] - radius, 0 }, new[] { point[0], point[1] + radius, 0 }, "SG_CENTRE_LINES");
            }
        }

        private void Section(Context context)
        {
            var b = context.Bounds;
            var sketch = (Sketch)context.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var lower = Transform(new[] { b[0] - 0.005, b[1] - 0.005, 0.0 }, matrix);
            var upper = Transform(new[] { b[2] + 0.005, b[3] + 0.005, 0.0 }, matrix);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(context.View.Name);
            context.View.FocusLocked = true;
            var segments = drawing.SketchManager.CreateCornerRectangle(lower[0], lower[1], 0, upper[0], upper[1], 0) as object[];
            drawing.ClearSelection2(true);
            if (segments != null)
            {
                foreach (SketchSegment segment in segments)
                {
                    segment.Select4(true, null);
                }
            }

            double depth = geometry.Cylinders.Where(c => c.Direction == geometry.Axis).Max(c => c.Radius);
            bool section = sheetDocument.CreateBreakOutSection(depth);
            context.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            drawing.ClearSelection2(true);
            if (!section)
            {
                Warning("Longitudinal broken-out section was not created.");
            }

            drawing.ForceRebuild3(false);
            Refresh(context);
        }

        private void Configure()
        {
            var layers = (LayerMgr)drawing.GetLayerManager();
            layers.AddLayer("SG_MEASUREMENT_REFERENCES", "Geometry-derived reference entities", 0, 0, 1);
            layers.AddLayer("SG_VIRTUAL_SHARPS", "Theoretical sharp-corner extensions", 0, 0, 1);
            layers.AddLayer("SG_CENTRE_LINES", "Axes and circular-feature centre marks", 0, 4, 1);
            layers.SetCurrentLayer("-None-");
            drawing.Extension.SetUserPreferenceInteger(13, 0, 6);
            drawing.Extension.SetUserPreferenceInteger(47, 0, 0);
            drawing.Extension.SetUserPreferenceInteger(24, 0, 2);
            drawing.Extension.SetUserPreferenceInteger(17, 0, 2);
            drawing.Extension.SetUserPreferenceInteger(15, 0, 2);
            ConfigureDimensionPresentation(layers);
            drawing.Extension.SetUserPreferenceInteger(SwApi.SectionLineDisplayStyle, SwApi.NoPreferenceOption, SwApi.StandardSectionWithoutConnector);
            drawing.Extension.SetUserPreferenceString(SwApi.DrawingHatchPattern, SwApi.NoPreferenceOption, SwApi.UniformMetalHatch);
            drawing.Extension.SetUserPreferenceDouble(SwApi.DrawingHatchScale, SwApi.NoPreferenceOption, 1);
            drawing.Extension.SetUserPreferenceDouble(SwApi.DrawingHatchAngle, SwApi.NoPreferenceOption, 0);
            result.EndOnlySectionMarks = true;
            drawing.Extension.SetUserPreferenceToggle(SwApi.SectionLabelsPerStandard, SwApi.NoPreferenceOption, false);
            drawing.Extension.SetUserPreferenceToggle(SwApi.DetailLabelsPerStandard, SwApi.NoPreferenceOption, false);
            drawing.Extension.SetUserPreferenceInteger(SwApi.SectionLabelName, SwApi.NoPreferenceOption, SwApi.CustomViewLabelText);
            drawing.Extension.SetUserPreferenceString(SwApi.SectionCustomName, SwApi.NoPreferenceOption, "РОЗРІЗ");
            drawing.Extension.SetUserPreferenceInteger(SwApi.SectionLabelScale, SwApi.NoPreferenceOption, SwApi.NoViewLabelText);
            drawing.Extension.SetUserPreferenceInteger(SwApi.DetailLabelName, SwApi.NoPreferenceOption, SwApi.NoViewLabelText);
            drawing.Extension.SetUserPreferenceInteger(SwApi.DetailLabelScale, SwApi.NoPreferenceOption, SwApi.CustomViewLabelText);
            drawing.Extension.SetUserPreferenceString(SwApi.DetailCustomScale, SwApi.NoPreferenceOption, "Масштаб");
            foreach (int preference in SwApi.ViewLabelTextFormats)
            {
                var labelFont = drawing.Extension.GetUserPreferenceTextFormat(preference, SwApi.NoPreferenceOption) as TextFormat;
                if (labelFont == null)
                {
                    continue;
                }

                labelFont.TypeFaceName = "GOST Type BU";
                labelFont.CharHeight = TextHeight;
                labelFont.Bold = false;
                labelFont.Italic = false;
                drawing.Extension.SetUserPreferenceTextFormat(preference, SwApi.NoPreferenceOption, labelFont);
            }
            foreach (int preference in new[]
            {
                4,
                5,
                6,
                7,
                13,
                19,
                195,
                196,
                219
            }

            )
            {
                drawing.SetUserPreferenceToggle(preference, false);
            }

            foreach (int kind in new[]
            {
                0,
                1
            }

            )
            {
                var font = (TextFormat)drawing.GetUserPreferenceTextFormat(kind);
                font.TypeFaceName = "GOST Type BU";
                font.CharHeight = TextHeight;
                font.Italic = false;
                drawing.SetUserPreferenceTextFormat(kind, font);
            }
        }

        private void TitleBlock(ModelDoc2 model)
        {
            string stem = Path.GetFileNameWithoutExtension(model.GetPathName());
            string code = ModelNaming.Prefix(stem);
            string description = code.Length > 0 ? stem.Substring(code.Length).Trim() : stem;
            var properties = drawing.Extension.CustomPropertyManager[""];
            properties.Add3("Designation", SwApi.CustomPropertyText, code, 2);
            properties.Add3("Description", SwApi.CustomPropertyText, description, 2);
            properties.Add3("SheetNumber", SwApi.CustomPropertyText, "1", 2);
            if (model.GetType() == SwApi.PartDocument)
            {
                string database = "";
                string material = ((PartDoc)model).GetMaterialPropertyName2("", out database);
                var materialNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    {
                        "Простая углеродистая сталь",
                        "Звичайна вуглецева сталь"
                    },
                    {
                        "Plain Carbon Steel",
                        "Звичайна вуглецева сталь"
                    },
                    {
                        "Легированная сталь",
                        "Легована сталь"
                    },
                    {
                        "Нержавеющая сталь",
                        "Нержавіюча сталь"
                    },
                    {
                        "Алюминий",
                        "Алюміній"
                    },
                    {
                        "Stainless Steel (ferritic)",
                        "Феритна нержавіюча сталь"
                    },
                    {
                        "Stainless Steel",
                        "Нержавіюча сталь"
                    },
                    {
                        "Alloy Steel",
                        "Легована сталь"
                    },
                    {
                        "Aluminum",
                        "Алюміній"
                    },
                    {
                        "Gray Cast Iron",
                        "Сірий чавун"
                    },
                    {
                        "Cast Iron",
                        "Чавун"
                    }
                };
                if (material != null && materialNames.ContainsKey(material))
                {
                    material = materialNames[material];
                }

                if (!string.IsNullOrWhiteSpace(material))
                {
                    properties.Add3("Material", SwApi.CustomPropertyText, material, 2);
                }
            }

            if (!string.IsNullOrWhiteSpace(manufacturing.Material))
            {
                properties.Add3("Material", SwApi.CustomPropertyText, manufacturing.Material, SwApi.ReplaceProperty);
                result.MaterialSpecification = manufacturing.Material;
            }

            if (model.GetType() == SwApi.PartDocument && manufacturingSources.Any(source => source.Model == model && source.Data.IsMultibody)
                && string.IsNullOrWhiteSpace(manufacturing.Material))
            {
                properties.Add3("Material", SwApi.CustomPropertyText, "Див. перелік заготовок", SwApi.ReplaceProperty);
                result.MaterialSpecification = "Див. перелік заготовок";
            }

            try
            {
                var mass = (MassProperty)model.Extension.CreateMassProperty();
                if (mass != null && mass.Mass > 0)
                {
                    properties.Add3("Mass", SwApi.CustomPropertyText, mass.Mass.ToString("0.###", CultureInfo.GetCultureInfo("uk-UA")), 2);
                }
            }
            catch (Exception ex)
            {
                log("WARN mass unavailable: " + ex.Message);
            }

            var sheet = (Sheet)sheetDocument.GetCurrentSheet();
            var view = (View)sheetDocument.GetFirstView();
            var notes = view.GetNotes() as object[];
            if (notes == null)
            {
                return;
            }

            foreach (Note note in notes)
            {
                string name = note.GetName();
                if (name == "DSTU_Designation")
                {
                    note.SetText(code);
                }

                if (name == "DSTU_Name" || name == "DSTU_Description")
                {
                    note.SetText(description);
                }

                if (name == "DSTU_SheetNumber")
                {
                    note.SetText("1");
                }

                if (name == "DSTU_SheetCount")
                {
                    note.SetText("1");
                }
            }
        }

        public DrawingResult Generate(ModelDoc2 model, string templateFolder, string output, string paper, bool exportPdf, IEnumerable<StandardProduct> unavailableProducts = null)
        {
            assemblyBomTemplate = model.GetType() == SwApi.AssemblyDocument ? SolidWorksResources.RequireBomTemplate(sw.GetExecutablePath()) : null;
            if (assemblyBomTemplate != null)
            {
                log("BOM resource verified: " + assemblyBomTemplate);
            }
            missingProducts = unavailableProducts == null ? new StandardProduct[0] : unavailableProducts.ToArray();
            sourceModel = model;
            log("STAGE reading manufacturing data");
            var analysisClock = System.Diagnostics.Stopwatch.StartNew();
            manufacturing = ManufacturingData.Read(model, log);
            documentManufacturing = manufacturing;
            log("TIMING manufacturing data | " + analysisClock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " seconds");
            exactExtrema.Clear();
            log("STAGE reading model geometry");
            analysisClock.Restart();
            bool previousCommandState = sw.CommandInProgress;
            try
            {
                sw.CommandInProgress = true;
                geometry = Geometry.Read(model);
                manufacturingSources = ReadManufacturingSources(model);
                if (model.GetType() == SwApi.PartDocument && manufacturingSources.Any(source => source.Model == model))
                {
                    geometry.Family = "weldment";
                }
                PrepareManufacturingViews();
            }
            finally
            {
                sw.CommandInProgress = previousCommandState;
            }
            log("TIMING model geometry | " + analysisClock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " seconds");
            if (Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) > LongPartThreshold)
            {
                string diagnosticFolder = Path.Combine(output, "Diagnostics");
                Directory.CreateDirectory(diagnosticFolder);
                File.WriteAllText(Path.Combine(diagnosticFolder, Path.GetFileNameWithoutExtension(model.GetPathName()) + ".break-geometry.json"),
                    new System.Web.Script.Serialization.JavaScriptSerializer { MaxJsonLength = int.MaxValue }
                        .Serialize(new { geometry.Bounds, geometry.BreakFaces }), System.Text.Encoding.UTF8);
            }
            widePlate = geometry.Family == "plate" && Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) > LongPartThreshold;
            if (geometry.Family == "assembly")
            {
                manufacturing.Threads.AddRange(geometry.AssemblyThreads);
                for (int axis = 0; axis < 3; axis++)
                {
                    geometry.Bounds[axis] = Extreme(axis, false)[axis];
                    geometry.Bounds[axis + 3] = Extreme(axis, true)[axis];
                }
            }

            covered.Clear();
            result = new DrawingResult
            {
                Model = Path.GetFileName(model.GetPathName()),
                Family = geometry.Family
            };
            log("FAMILY " + geometry.Family);
            int modelActivationError = 0;
            sw.ActivateDoc3(model.GetTitle(), false, 0, ref modelActivationError);
            foreach (var named in new Dictionary<string, int>
            {
                {
                    "Front",
                    SwApi.FrontView
                },
                {
                    "Top",
                    SwApi.TopView
                },
                {
                    "Right",
                    SwApi.RightView
                },
                {
                    "Isometric",
                    SwApi.IsometricView
                },
                {
                    "Back",
                    2
                },
                {
                    "Left",
                    3
                },
                {
                    "Bottom",
                    6
                }
            }

            )
            {
                model.ShowNamedView2("", named.Value);
                model.NameView("SG_" + named.Key);
            }

            int modelError = 0, modelWarning = 0;
            if (!model.Save3(SwApi.SaveSilent, ref modelError, ref modelWarning))
            {
                throw new InvalidOperationException("Cannot save named views in the owned model copy: " + modelError
                    + "; warnings=" + modelWarning + "; path=" + model.GetPathName()
                    + ". Check write access and whether this output copy is open in another application.");
            }

            var candidates = SheetPlan.Candidates(paper).ToArray();
            var documentGeometry = geometry;
            layoutScaleLimit = 2;
            bodyDetailScaleLimit = 1;
            int scaleRetries = 0;
            for (int specIndex = 0; specIndex < candidates.Length; specIndex++)
            {
                var spec = candidates[specIndex];
                covered.Clear();
                viewContexts.Clear();
                layoutNotes.Clear();
                plannedDimensions.Clear();
                sheetObstacles.Clear();
                bodyViewRegions.Clear();
                fixedManufacturingCaptions.Clear();
                currentSheetCentreStart = 0;
                result = new DrawingResult
                {
                    Model = Path.GetFileName(model.GetPathName()),
                    Family = geometry.Family,
                    Paper = spec.Name
                };
                bool large = spec.Landscape;
                sheetWidth = spec.Width;
                sheetHeight = spec.Height;
                log("PAPER trying " + spec.Name + " " + (sheetWidth * 1000) + "x" + (sheetHeight * 1000) + " mm");
                string template = Path.Combine(templateFolder, spec.Template);
                drawing = sw.NewDocument(template, spec.PaperCode, spec.Width, spec.Height) as ModelDoc2;
                if (drawing == null)
                {
                    throw new InvalidOperationException("Cannot create drawing from " + template);
                }

                try
                {
                    sheetDocument = (DrawingDoc)drawing;
                    drawing.Visible = true;
                    ActivateDrawing();
                    PrepareFrame(output, template);
                    VerifyFrame("creation");
                    Configure();
                    TitleBlock(model);
                    ActivateDrawing();
                    VerifyFrame("configuration");
                    double x = spec.MainX;
                    double maxWidth = spec.MainWidth;
                    if (geometry.Family == "weldment")
                    {
                        WeldmentOverview();
                    }
                    else if (geometry.Family == "solid")
                    {
                        bool wideSolid = Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) > LongPartThreshold;
                        var main = MakeView(MainFaceView(), wideSolid ? sheetWidth / 2 : spec.MainX, sheetHeight * 0.72,
                            wideSolid ? sheetWidth - WideViewMargin : spec.MainWidth,
                            wideSolid ? sheetHeight * 0.32 : spec.MainHeight, 2, false);
                        if (wideSolid && paper == "auto" && main.View.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
                        {
                            throw new SheetCapacityException("The long solid profile needs a wider sheet for readable feature dimensions.");
                        }
                        ProfileDimensions(main);
                        Overall(main, 1, "right", "overall-height");
                        var side = ProjectedView(main, wideSolid ? sheetWidth / 2 : spec.MainX,
                            sheetHeight * (wideSolid ? 0.34 : 0.40), wideSolid ? sheetWidth - WideViewMargin : spec.MainWidth,
                            sheetHeight * (wideSolid ? 0.28 : 0.32));
                        int depthAxis = Math.Abs(side.Matrix[geometry.Axis * 3]) > Math.Abs(side.Matrix[geometry.Axis * 3 + 1]) ? 0 : 1;
                        Overall(side, depthAxis, depthAxis == 0 ? "bottom" : "right", "overall-depth");
                        MountingBore(side);
                    }
                    else if (geometry.Family == "plate")
                    {
                        var main = MakeView(MainFaceView(), widePlate ? sheetWidth / 2 : x,
                            widePlate ? sheetHeight * 0.72 : spec.MainY,
                            widePlate ? sheetWidth - WideViewMargin : maxWidth,
                            widePlate ? sheetHeight * 0.32 : spec.MainHeight, 2, false);
                        if (paper == "auto" && main.View.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
                        {
                            throw new SheetCapacityException("Main profile would be too small for its feature dimensions.");
                        }

                        ProfileDimensions(main);
                        if (!large || widePlate)
                        {
                            Overall(main, 1, "right", "overall-height");
                        }

                        verticalPlateSide = large && !widePlate;
                        int normal = Enumerable.Range(0, 3).OrderByDescending(axis => Math.Abs(main.Matrix[axis * 3 + (large ? 0 : 1)])).First();
                        var side = ProjectedView(main,
                            widePlate ? sheetWidth / 2 : large ? sheetWidth * 0.79 : x,
                            widePlate ? sheetHeight * 0.34 : large ? spec.MainY : sheetHeight * 0.31,
                            widePlate ? sheetWidth - WideViewMargin : large ? sheetWidth * 0.12 : maxWidth,
                            widePlate ? sheetHeight * 0.28 : large ? spec.MainHeight : 0.025);
                        if (large && !widePlate)
                        {
                            Overall(side, 0, "bottom", "thickness");
                            Overall(side, 1, "right", "overall-height");
                        }
                        else
                        {
                            Overall(side, 1, "right", "thickness");
                        }
                    }
                    else if (geometry.Family == "assembly")
                    {
                        if (!large)
                        {
                            throw new SheetCapacityException("Assembly views and the parts list require a wider sheet.");
                        }

                        AssemblyViews(model);
                    }
                    else if (geometry.Family == "bushing" || geometry.Family == "turned")
                    {
                        var main = MakeView(SideView(geometry.Axis), x, spec.MainY, maxWidth, spec.MainHeight, 2, true);
                        if (geometry.Cylinders.Any(c => c.Bore))
                        {
                            Section(main);
                        }

                        Overall(main, 0, "bottom", "overall-length");
                        CircularDimensions(main);
                        ChamferDimensions(main);
                    }
                    else if (geometry.Family == "shaft")
                    {
                        var main = MakeView(SideView(geometry.Axis), sheetWidth / 2, sheetHeight * 0.70, sheetWidth - 0.110, sheetHeight * 0.29, 2, true);
                        if (paper == "auto" && main.View.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
                        {
                            throw new SheetCapacityException("The shaft needs more space for shoulder dimensions and sections.");
                        }

                        ShaftStations(main);
                        Overall(main, 0, "bottom", "overall-length");
                        ChamferDimensions(main);
                        CircularDimensions(main);
                        ShaftSections(main);
                    }
                    else
                    {
                        var main = MakeView(MainFaceView(), x, spec.MainY, maxWidth, spec.MainHeight, 2, false);
                        if (paper == "auto" && main.View.ScaleDecimal < SheetPlan.MinimumMainScale(geometry))
                        {
                            throw new SheetCapacityException("Circular features require a larger main view.");
                        }

                        CircularDimensions(main);
                        HoleDimensions(main);
                        GearPlan gearPlan = null;
                        if (geometry.Family == "gear")
                        {
                            gearPlan = GearProfileDimensions(main);
                        }

                        foreach (var boundary in geometry.Boundaries.Where(loop => !loop.Outer))
                        {
                            var polygon = ProfilePlanner.RegularPolygon(boundary, main.Matrix);
                            if (polygon != null && polygon.Axis >= 0)
                            {
                                Span(main, polygon.A, polygon.B, polygon.Axis, polygon.Axis == 0 ? "bottom" : "left", polygon.Role, 1);
                                if (committedDisplay != null)
                                {
                                    committedDisplay.SetText(SwApi.DimensionSuffix, " (" + boundary.Edges.Count(edge => edge.Kind == "line") / 2 + " місця)");
                                }

                                continue;
                            }

                            foreach (var flats in ProfilePlanner.OpposedFlats(boundary, main.Matrix))
                            {
                                Span(main, flats.A, flats.B, flats.Axis, flats.Axis == 0 ? "bottom" : "left", flats.Role, 1);
                            }
                        }

                        if (gearPlan != null && gearPlan.Bevel != null)
                        {
                            GearBevelViews(main, gearPlan);
                        }
                        else
                        {
                            var side = ProjectedView(main, x, sheetHeight * 0.34, maxWidth, 0.024);
                            Overall(side, 1, "right", "thickness");
                        }
                    }

                    AddThreadAnnotations();
                    for (int first = 0; first < viewContexts.Count; first++)
                    {
                        for (int second = first + 1; second < viewContexts.Count; second++)
                        {
                            if (NativeLayout.Overlap(viewContexts[first].Bounds, viewContexts[second].Bounds, 0.003))
                            {
                                throw new SheetCapacityException("Native view outlines overlap; separate projections need additional sheet space.");
                            }
                        }
                    }
                    NormalizeSectionHatching();
                    foreach (var context in viewContexts)
                    {
                        Centerlines(context);
                    }

                    drawing.ForceRebuild3(false);
                    drawing.GraphicsRedraw2();
                    if (geometry.Family == "assembly")
                    {
                        PlaceAssemblySectionCaptions();
                    }
                    AddTechnicalRequirements();
                    var annotationNotes = layoutNotes.Concat(viewContexts.SelectMany(context => (context.View.GetNotes() as object[] ?? new object[0]).OfType<Note>())).Distinct()
                        .Where(note => ((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation).ToArray();
                    log("LAYOUT moved=" + NativeLayout.Arrange(drawing, viewContexts.Select(context => context.View), sheetWidth, sheetHeight, annotationNotes, log, plannedDimensions, result.CentreLines, result.CentredDimensions, sheetObstacles));
                    result.SheetCentreLines[((Sheet)sheetDocument.GetCurrentSheet()).GetName()] = result.CentreLines.ToList();
                    result.DimensionRowsVersion = 1;
                    ActivateDrawing();
                    RestoreFrameIfNeeded();
                    VerifyFrame("layout");
                    if (manufacturingSources.Count > 0)
                    {
                        try
                        {
                            ManufacturingSheets(spec, model);
                        }
                        finally
                        {
                            sourceModel = model;
                            geometry = documentGeometry;
                            manufacturing = documentManufacturing;
                            currentBodyGroup = null;
                            currentBodyRegion = null;
                            currentBodyRight = null;
                            currentBodyUp = null;
                        }
                    }
                    else
                    {
                        result.SheetNames = (string[])sheetDocument.GetSheetNames();
                    }
                    var referenceLayer = (Layer)((LayerMgr)drawing.GetLayerManager()).GetLayer("SG_MEASUREMENT_REFERENCES");
                    referenceLayer.Visible = false;
                    drawing.ForceRebuild3(false);
                    drawing.GraphicsRedraw2();
                    Directory.CreateDirectory(Path.Combine(output, "Drawings"));
                    string stem = Path.GetFileNameWithoutExtension(model.GetPathName());
                    result.Drawing = Path.Combine(output, "Drawings", stem + ".SLDDRW");
                    int error = 0, warning = 0;
                    if (!drawing.Extension.SaveAs(result.Drawing, SwApi.SaveCurrentVersion, SwApi.SaveSilent, null, ref error, ref warning))
                    {
                        throw new InvalidOperationException("Drawing save failed: " + error);
                    }

                    if (exportPdf)
                    {
                        Directory.CreateDirectory(Path.Combine(output, "PDF"));
                        result.Pdf = Path.Combine(output, "PDF", stem + ".pdf");
                        int pdfWarnings = PdfExport.Save(sw, drawing, result.Pdf, true);
                        if (pdfWarnings != 0)
                        {
                            Warning("PDF export warning flags: " + pdfWarnings);
                        }
                    }

                    return result;
                }
                catch (SheetCapacityException ex)
                {
                    log("PAPER " + spec.Name + " insufficient: " + ex.Message);
                    double usedScale = viewContexts.Count == 0 ? 0 : viewContexts[0].View.ScaleDecimal;
                    double minimumScale = SheetPlan.MinimumMainScale(geometry);
                    double nextScale = SheetPlan.NextSmallerScale(usedScale);
                    if (nextScale >= minimumScale && nextScale > 0 && scaleRetries < MaximumScaleRetriesPerSheet)
                    {
                        if (result.BodyViews.Count > 0)
                        {
                            bodyDetailScaleLimit = nextScale;
                        }
                        else
                        {
                            layoutScaleLimit = nextScale;
                        }
                        scaleRetries++;
                        log("PAPER retrying " + spec.Name + " at " + (result.BodyViews.Count > 0 ? "body detail" : "main")
                            + " scale limit " + (result.BodyViews.Count > 0 ? bodyDetailScaleLimit : layoutScaleLimit).ToString(CultureInfo.InvariantCulture));
                        specIndex--;
                        continue;
                    }
                    layoutScaleLimit = 2;
                    bodyDetailScaleLimit = 1;
                    scaleRetries = 0;
                    if (spec == candidates.Last())
                    {
                        if (exportPdf)
                        {
                            string diagnostics = Path.Combine(output, "Diagnostics");
                            Directory.CreateDirectory(diagnostics);
                            int diagnosticError = 0, diagnosticWarning = 0;
                            drawing.Extension.SaveAs(Path.Combine(diagnostics, Path.GetFileNameWithoutExtension(model.GetPathName()) + ".rejected.pdf"), SwApi.SaveCurrentVersion, SwApi.SaveSilent, null, ref diagnosticError, ref diagnosticWarning);
                        }

                        throw;
                    }
                }
                finally
                {
                    sw.CloseDoc(drawing.GetTitle());
                    drawing = null;
                    sheetDocument = null;
                }
            }

            throw new SheetCapacityException("No supported sheet format fits the drawing.");
        }
    }
}
