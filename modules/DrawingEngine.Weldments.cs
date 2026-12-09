using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class BodyDrawingView
    {
        public string View, Sheet, Model, Group;
        public string[] Bodies;
        public int Position;
    }

    public sealed class ManufacturingSourceResult
    {
        public string Model, ParentPosition;
        public int Quantity;
        public List<WeldmentItem> Items;
    }

    public sealed class WeldmentPosition
    {
        public int Position;
        public string Group, Body, View, Sheet, Note;
        public double[] ModelPoint, PaperPoint;
        public double Clearance;
    }

    public sealed partial class DrawingEngine
    {
        private const double StockRowPitch = 0.0045;
        private const double StockRowPadding = 0.002;
        private const double StockCaptionHeight = 0.006;
        private const double StockTableLeft = 0.025;
        private const double StockTableWidth = 0.160;
        private const double StockOverviewTableTop = 0.145;
        private const double ManufacturingBottom = 0.070;
        private const double ManufacturingTopMargin = 0.015;
        private const double ManufacturingHeadingTopMargin = 0.023;
        private const double ManufacturingHeadingGap = 0.014;
        private const double BodyMainWidth = 0.100;
        private const double BodyMainHeight = 0.035;
        private const double BodySideHeight = 0.030;
        private const double BodyProfileWidth = 0.050;
        private const double BodyProfileHeight = 0.060;
        private const double BodyMainOffset = 0.038;
        private const double BodySideOffset = 0.076;
        private const double BodyTubeOffset = 0.045;
        private const double BodyScaleCaptionOffset = 0.014;
        private const double BodySideCaptionOffset = 0.059;
        private const int TopLeftTableAnchor = 1;
        private const int BodiesPerDetailSheet = 2;
        private const double MinimumBendEdgeLength = 0.010;
        private const double StockDimensionToleranceMm = 0.01;

        private sealed class ManufacturingSource
        {
            public ModelDoc2 Model;
            public WeldmentData Data;
            public int Quantity = 1;
            public string ParentPosition = "";
            public bool Details;
            public Dictionary<int, PartGeometry> Bodies = new Dictionary<int, PartGeometry>();
        }

        private List<ManufacturingSource> manufacturingSources = new List<ManufacturingSource>();
        private readonly List<double[]> sheetObstacles = new List<double[]>();
        private readonly HashSet<Note> fixedManufacturingCaptions = new HashSet<Note>();
        private readonly Dictionary<string, double[]> bodyViewRegions = new Dictionary<string, double[]>();
        private readonly Dictionary<string, string> completedProfiles = new Dictionary<string, string>();
        private string currentBodyGroup;
        private int currentBodyPosition;
        private double[] currentBodyRegion;
        private int currentSheetCentreStart;
        private double[] currentBodyRight, currentBodyUp;
        private bool currentBodyProfile;
        private double bodyDetailScaleLimit = 1;

        private List<ManufacturingSource> ReadManufacturingSources(ModelDoc2 model)
        {
            var sources = new List<ManufacturingSource>();
            if (model.GetType() == SwApi.PartDocument)
            {
                var data = WeldmentData.Read(model, log);
                if (data.IsMultibody)
                {
                    sources.Add(new ManufacturingSource { Model = model, Data = data, Details = true });
                }
                return sources;
            }
            var components = (((AssemblyDoc)model).GetComponents(true) as object[] ?? new object[0]).Cast<Component2>()
                .Where(component => !component.IsSuppressed() && !component.IsHidden(true) && component.GetModelDoc2() is PartDoc)
                .GroupBy(component => component.GetPathName().ToLowerInvariant() + "|" + component.ReferencedConfiguration).ToArray();
            foreach (var group in components)
            {
                var component = group.First();
                var part = (ModelDoc2)component.GetModelDoc2();
                string currentConfiguration = ((Configuration)part.ConfigurationManager.ActiveConfiguration).Name;
                if (!string.Equals(currentConfiguration, component.ReferencedConfiguration, StringComparison.OrdinalIgnoreCase))
                {
                    part.ShowConfiguration2(component.ReferencedConfiguration);
                }
                var data = WeldmentData.Read(part, log);
                if (data.IsMultibody && naming.HasDesignation(part.GetPathName()))
                {
                    sources.Add(new ManufacturingSource { Model = part, Data = data, Quantity = group.Count(), Details = false });
                }
            }
            return sources;
        }

        private void PrepareManufacturingViews()
        {
            string ownedFolder = Path.GetFullPath(Path.GetDirectoryName(sourceModel.GetPathName()));
            foreach (var source in manufacturingSources.Where(item => item.Details))
            {
                if (!string.Equals(Path.GetFullPath(Path.GetDirectoryName(source.Model.GetPathName())), ownedFolder, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException("Manufacturing detail model is outside the owned snapshot: " + source.Model.GetPathName());
                }
                WorkingModelAccess.RequireDocumentWriteAccess(source.Model, source.Data.Model, log);
                source.Model.ShowConfiguration2(source.Data.Configuration);
                var bodies = (((PartDoc)source.Model).GetBodies2(0, true) as object[] ?? new object[0]).Cast<Body2>().ToDictionary(body => body.Name);
                foreach (var item in source.Data.Items)
                {
                    item.NativeBodies = item.BodyNames.Select(name => bodies[name]).ToArray();
                    var bodyGeometry = Geometry.Read(source.Model, new[] { item.NativeBodies[0] });
                    source.Bodies[item.Position] = bodyGeometry;
                    BodyViewFrame.Directions(bodyGeometry, item.Tube, out item.LongDirection, out item.UpDirection);
                    item.StandardProfile = item.Tube && TubeProfilePlanning.MatchesStandardSection(item.Description, bodyGeometry, item.LongDirection, item.UpDirection);
                    if (item.StandardProfile)
                    {
                        log("STANDARD TUBE profile dimensions specified by designation; end view omitted: " + item.Description);
                    }
                    log("BODY FRAME " + item.Group + "; body=" + item.BodyNames[0] + "; along=" + string.Join(",", item.LongDirection)
                        + "; up=" + string.Join(",", item.UpDirection));
                    item.SideView = "WeldBody_" + item.Position + "_Side";
                    item.EndView = "WeldBody_" + item.Position + "_End";
                    item.PlanView = "WeldBody_" + item.Position + "_Plan";
                    BodyViewFrame.SaveNamed(sw, source.Model, item.SideView, item.LongDirection, item.UpDirection);
                    if (!item.StandardProfile)
                    {
                        BodyViewFrame.SaveNamed(sw, source.Model, item.EndView, BodyViewFrame.Cross(item.UpDirection, item.LongDirection), item.UpDirection);
                    }
                    if (!item.Tube)
                    {
                        BodyViewFrame.SaveNamed(sw, source.Model, item.PlanView, item.LongDirection, BodyViewFrame.Cross(item.LongDirection, item.UpDirection));
                    }
                }
                int error = 0, warning = 0;
                if (!source.Model.Save3(SwApi.SaveSilent, ref error, ref warning))
                {
                    throw new InvalidOperationException("Cannot save body view orientations in owned model: " + error + "; " + source.Data.Model);
                }
            }
        }

        private Note ManufacturingNote(string text, double x, double y)
        {
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            var note = (Note)drawing.InsertNote(text);
            var annotation = (Annotation)note.GetAnnotation();
            var font = (TextFormat)annotation.GetTextFormat(0);
            font.TypeFaceName = "GOST Type BU";
            font.CharHeight = TextHeight;
            annotation.SetTextFormat(0, false, font);
            annotation.Layer = "-None-";
            annotation.SetPosition2(x, y, 0);
            layoutNotes.Add(note);
            return note;
        }

        private static string WrapStockText(string text, int characters)
        {
            var result = new List<string>();
            foreach (string paragraph in (text ?? "").Split('\n'))
            {
                string remaining = paragraph;
                while (remaining.Length > characters)
                {
                    int end = remaining.LastIndexOf(' ', characters);
                    if (end <= 0)
                    {
                        end = characters;
                    }
                    result.Add(remaining.Substring(0, end));
                    remaining = remaining.Substring(end).TrimStart();
                }
                result.Add(remaining);
            }
            return string.Join("\n", result);
        }

        private double StockTable(ManufacturingSource source, double top, bool parentSummary)
        {
            double width = Math.Min(sheetWidth - 0.050, parentSummary ? StockTableWidth * 2 : StockTableWidth);
            double factor = width / StockTableWidth;
            var widths = new[] { 0.009, 0.055, 0.023, 0.011, 0.014, 0.014, 0.034 }.Select(value => value * factor).ToArray();
            var rows = new List<string[]> { new[] { "Поз.", "Профіль / найменування", "L, мм", "Кіл.", "Кут 1", "Кут 2", "Матеріал" } };
            foreach (var item in source.Data.Items)
            {
                rows.Add(new[] { item.Position.ToString(CultureInfo.InvariantCulture), item.Description,
                    WeldmentData.Format(item.LengthMm), (item.Quantity * source.Quantity).ToString(CultureInfo.InvariantCulture),
                    item.Angle1, item.Angle2, item.Material });
            }
            for (int row = 0; row < rows.Count; row++)
            {
                for (int column = 0; column < widths.Length; column++)
                {
                    rows[row][column] = WrapStockText(rows[row][column], Math.Max(3, (int)(widths[column] / (TextHeight * 0.60))));
                }
            }
            var heights = rows.Select(cells => Math.Max(2, cells.Max(cell => cell.Split('\n').Length)) * StockRowPitch + StockRowPadding).ToArray();
            double height = heights.Sum();
            if (top - height < ManufacturingBottom)
            {
                throw new SheetCapacityException("The cut list does not fit above the title block.");
            }
            sheetDocument.ActivateView("");
            var table = sheetDocument.InsertTableAnnotation2(false, StockTableLeft, top, TopLeftTableAnchor, "", rows.Count, widths.Length);
            if (table == null)
            {
                throw new InvalidOperationException("Cannot create a manufacturing cut-list table.");
            }
            var font = (TextFormat)table.GetTextFormat();
            font.TypeFaceName = "GOST Type BU";
            font.CharHeight = TextHeight;
            table.SetTextFormat(false, font);
            for (int row = 0; row < rows.Count; row++)
            {
                for (int column = 0; column < widths.Length; column++)
                {
                    table.Text2[row, column, false] = rows[row][column];
                }
                table.SetRowHeight(row, heights[row], 0);
            }
            for (int column = 0; column < widths.Length; column++)
            {
                table.SetColumnWidth(column, widths[column], 0);
            }
            string caption = "Заготовки";
            if (parentSummary)
            {
                caption += ": " + Path.GetFileNameWithoutExtension(source.Data.Model);
                if (source.ParentPosition.Length > 0)
                {
                    caption += " (поз. " + source.ParentPosition + ")";
                }
            }
            ManufacturingNote(caption, StockTableLeft, top + StockCaptionHeight);
            var box = new[] { StockTableLeft, top - height, StockTableLeft + widths.Sum(), top + StockCaptionHeight };
            sheetObstacles.Add(box);
            result.ManufacturingTables.Add(new ManufacturingSourceResult { Model = source.Data.Model, ParentPosition = source.ParentPosition,
                Quantity = source.Quantity, Items = source.Data.Items });
            log("CUT TABLE " + Path.GetFileName(source.Data.Model) + "; rows=" + source.Data.Items.Count + "; height=" + height);
            return top - height;
        }

        private void WeldmentOverview()
        {
            var source = manufacturingSources.Single(item => item.Model == sourceModel);
            StockTable(source, StockOverviewTableTop, false);
            var main = MakeView(MainFaceView(), sheetWidth / 2, sheetHeight - 0.043, sheetWidth - 0.050, 0.035, 0.4, false);
            Overall(main, 0, "top", "weldment-overall-length");
            Overall(main, 1, "right", "weldment-overall-height");
            RepeatedElementCallouts(main);
            var side = ProjectedView(main, sheetWidth / 2, sheetHeight - 0.104, sheetWidth - 0.050, 0.075);
            Overall(side, 1, "left", "weldment-overall-depth");
            WeldmentItemPositions(source, new[] { main, side });
        }

        private const double ItemLeaderOffset = 0.012;
        private const double ItemLeaderPitch = 0.010;
        private const double ItemLeaderFramePadding = 0.002;

        private sealed class WeldmentLeaderPlan
        {
            public WeldmentItem Item;
            public Context Context;
            public BodyLeaderTarget Target;
            public bool Left;
        }

        private void WeldmentItemPositions(ManufacturingSource source, Context[] contexts)
        {
            var triangles = new List<LeaderTriangle>();
            foreach (var body in source.Data.Items.SelectMany(item => item.NativeBodies))
            {
                foreach (Face2 face in (body.GetFaces() as object[] ?? new object[0]))
                {
                    var values = face.GetTessTriangles(true) as Array;
                    if (values == null)
                    {
                        continue;
                    }
                    var coordinates = values.Cast<object>().Select(Convert.ToDouble).ToArray();
                    for (int at = 0; at + 8 < coordinates.Length; at += 9)
                    {
                        triangles.Add(new LeaderTriangle { Body = body.Name,
                            Points = Enumerable.Range(0, 3).Select(index => coordinates.Skip(at + index * 3).Take(3).ToArray()).ToArray() });
                    }
                }
            }
            var scenes = contexts.ToDictionary(context => context, context => BodyLeaderPlanner.Project(triangles,
                point => PaperPoint(context, point), context.Break == null ? 0 : context.Break.Plan.Axis,
                context.Break == null ? null : context.Break.Plan.Ranges));
            var plans = new List<WeldmentLeaderPlan>();
            foreach (var item in source.Data.Items)
            {
                var best = contexts.Select(context => new WeldmentLeaderPlan { Item = item, Context = context,
                    Target = BodyLeaderPlanner.Locate(scenes[context], item.BodyNames) }).Where(plan => plan.Target != null)
                    .OrderByDescending(plan => plan.Target.Score).FirstOrDefault();
                if (best == null)
                {
                    throw new InvalidOperationException("No visible interior attachment exists for cut-list position " + item.Position + ": " + item.Group);
                }
                var selectedBody = item.NativeBodies.Single(body => body.Name == best.Target.Body);
                var exactPoint = (selectedBody.GetFaces() as object[] ?? new object[0]).Cast<Face2>().Select(face =>
                    face.GetClosestPointOn(best.Target.Model[0], best.Target.Model[1], best.Target.Model[2]) as double[])
                    .Where(point => point != null && point.Length >= 3).Select(point => point.Take(3).ToArray())
                    .OrderBy(point => Geometry.Distance(point, best.Target.Model)).First();
                var exactPaper = PaperPoint(best.Context, exactPoint);
                var visible = BodyLeaderPlanner.VisibleAt(scenes[best.Context], exactPaper[0], exactPaper[1]);
                if (visible == null || visible.Body != best.Target.Body)
                {
                    throw new InvalidOperationException("The exact surface attachment is occluded: cut-list position " + item.Position);
                }
                best.Target.Model = exactPoint;
                best.Target.Paper = exactPaper;
                best.Left = best.Target.Paper[0] < (best.Context.Bounds[0] + best.Context.Bounds[2]) / 2;
                plans.Add(best);
            }
            foreach (var lane in plans.GroupBy(plan => new { plan.Context, plan.Left }))
            {
                var ordered = lane.OrderBy(plan => plan.Target.Paper[1]).ToArray();
                double previous = ManufacturingBottom;
                foreach (var plan in ordered)
                {
                    var context = plan.Context;
                    var foot = plan.Target.Paper;
                    double y = Math.Max(foot[1], previous + ItemLeaderPitch);
                    previous = y;
                    double x = plan.Left ? Math.Max(StockTableLeft + ItemLeaderFramePadding, context.Bounds[0] - ItemLeaderOffset)
                        : Math.Min(sheetWidth - ItemLeaderOffset, context.Bounds[2] + ItemLeaderOffset);
                    var note = ManufacturingNote(plan.Item.Position.ToString(CultureInfo.InvariantCulture), x, y);
                    var annotation = (Annotation)note.GetAnnotation();
                    annotation.UseDocDispLeader = false;
                    annotation.SetLeader3(SwApi.UnderlinedLeader, 0, false, false, false, false);
                    if (!annotation.SetLeaderAttachmentPointAtIndex(0, foot[0], foot[1], 0))
                    {
                        throw new InvalidOperationException("Cannot attach cut-list item leader: " + plan.Item.Position);
                    }
                    if (annotation.GetArrowHeadCount() > 0)
                    {
                        annotation.SetArrowHeadStyleAtIndex(0, SwApi.DotArrow);
                    }
                    result.WeldmentPositions.Add(new WeldmentPosition { Position = plan.Item.Position, Group = plan.Item.Group,
                        Body = plan.Target.Body, View = context.View.Name, Sheet = ((Sheet)sheetDocument.GetCurrentSheet()).GetName(),
                        Note = note.GetName(), ModelPoint = plan.Target.Model, PaperPoint = new[] { foot[0], foot[1] }, Clearance = plan.Target.Clearance });
                    log("ITEM " + plan.Item.Position + "; group=" + plan.Item.Group + "; body=" + plan.Target.Body + "; view=" + context.View.Name
                        + "; interior clearance mm=" + (plan.Target.Clearance * 1000).ToString("0.###", CultureInfo.InvariantCulture));
                }
            }
        }

        private void NewManufacturingSheet(SheetSpec spec, string title, ModelDoc2 root)
        {
            var names = (string[])sheetDocument.GetSheetNames();
            string name = "Виготовлення " + names.Length.ToString(CultureInfo.InvariantCulture);
            if (!sheetDocument.NewSheet4(name, spec.PaperCode, SwApi.CustomSheetTemplate, 1, 1, true, preparedSheetFormat,
                spec.Width, spec.Height, "", 0, 0, 0, 0, 0, 0))
            {
                throw new InvalidOperationException("Cannot create a manufacturing continuation sheet.");
            }
            ResetSheetLayout();
            var savedManufacturing = manufacturing;
            manufacturing = documentManufacturing;
            TitleBlock(root);
            manufacturing = savedManufacturing;
            ManufacturingNote(title, StockTableLeft, sheetHeight - ManufacturingHeadingTopMargin);
        }

        private void ResetSheetLayout()
        {
            viewContexts.Clear();
            layoutNotes.Clear();
            sheetObstacles.Clear();
            bodyViewRegions.Clear();
            fixedManufacturingCaptions.Clear();
            currentBodyRegion = null;
            currentBodyGroup = null;
            currentBodyRight = null;
            currentBodyUp = null;
            exactExtrema.Clear();
            covered.Clear();
            currentSheetCentreStart = result.CentreLines.Count;
        }

        private void ArrangeCurrentSheet()
        {
            foreach (var context in viewContexts)
            {
                Centerlines(context);
            }
            drawing.ForceRebuild3(false);
            var notes = layoutNotes.Concat(viewContexts.SelectMany(context => (context.View.GetNotes() as object[] ?? new object[0]).OfType<Note>()))
                .Distinct().Where(note => ((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation).ToArray();
            var axes = result.CentreLines.Skip(currentSheetCentreStart).ToList();
            result.SheetCentreLines[((Sheet)sheetDocument.GetCurrentSheet()).GetName()] = axes;
            log("LAYOUT manufacturing sheet moved=" + NativeLayout.Arrange(drawing, viewContexts.Select(context => context.View),
                sheetWidth, sheetHeight, notes, log, plannedDimensions, axes, result.CentredDimensions, sheetObstacles, bodyViewRegions, fixedManufacturingCaptions));
        }

        private static string ManufacturingScale(double viewScale)
        {
            return viewScale >= 1 ? viewScale.ToString("0.###", CultureInfo.InvariantCulture) + ":1"
                : "1:" + (1 / viewScale).ToString("0.###", CultureInfo.InvariantCulture);
        }

        private void BodyScaleCaption(Context context, double y, bool rightColumn = false)
        {
            var note = ManufacturingNote("М " + ManufacturingScale(context.View.ScaleDecimal), rightColumn ? sheetWidth - 0.070 : context.Bounds[0], y);
            fixedManufacturingCaptions.Add(note);
        }

        private void ManufacturingSheets(SheetSpec spec, ModelDoc2 root)
        {
            var rootGeometry = geometry;
            var rootManufacturing = manufacturing;
            string firstSheet = ((Sheet)sheetDocument.GetCurrentSheet()).GetName();
            var summaries = manufacturingSources.Where(source => source.Model != root && !source.Details).ToArray();
            if (summaries.Length > 0)
            {
                NewManufacturingSheet(spec, "Заготовки складових частин", root);
                double top = sheetHeight - 0.040;
                foreach (var source in summaries)
                {
                    double estimate = (source.Data.Items.Count + 1) * 0.014;
                    if (top - estimate < ManufacturingBottom)
                    {
                        ArrangeCurrentSheet();
                        NewManufacturingSheet(spec, "Заготовки складових частин — продовження", root);
                        top = sheetHeight - 0.040;
                    }
                    top = StockTable(source, top, true) - 0.020;
                }
                ArrangeCurrentSheet();
            }
            var detailSources = manufacturingSources.Where(source => source.Details).ToArray();
            int slot = 0;
            completedProfiles.Clear();
            foreach (var source in detailSources)
            {
                sourceModel = source.Model;
                manufacturing = ManufacturingData.Read(source.Model, log);
                source.Model.ShowConfiguration2(source.Data.Configuration);
                foreach (var item in source.Data.Items)
                {
                    if (slot % BodiesPerDetailSheet == 0)
                    {
                        if (slot > 0)
                        {
                            ArrangeCurrentSheet();
                        }
                        NewManufacturingSheet(spec, "Елементи для виготовлення", root);
                    }
                    geometry = source.Bodies[item.Position];
                    covered.Clear();
                    exactExtrema.Clear();
                    int row = slot % BodiesPerDetailSheet;
                    double available = sheetHeight - ManufacturingTopMargin - ManufacturingHeadingGap - ManufacturingBottom;
                    double top = sheetHeight - ManufacturingTopMargin - ManufacturingHeadingGap - row * available / BodiesPerDetailSheet;
                    double bottom = top - available / BodiesPerDetailSheet;
                    currentBodyRegion = new[] { StockTableLeft, bottom, sheetWidth - 0.009, top - 0.007 };
                    currentBodyGroup = item.Group;
                    currentBodyPosition = item.Position;
                    string label = source.ParentPosition.Length == 0 ? item.Position.ToString(CultureInfo.InvariantCulture)
                        : source.Data.Items.Count == 1 ? source.ParentPosition : source.ParentPosition + "." + item.Position;
                    ManufacturingNote("Поз. " + label + ": " + item.Description + "; " + (item.Quantity * source.Quantity) + " шт.",
                        StockTableLeft, top - 0.002);
                    if (item.Tube)
                    {
                        TubeBodyViews(item, top, label);
                    }
                    else
                    {
                        SheetBodyViews(item, top);
                        if (item.Material.Length > 0)
                        {
                            ManufacturingNote(WrapStockText("Матеріал:\n" + item.Material, 24), sheetWidth - 0.070, top - BodyMainOffset);
                        }
                    }
                    slot++;
                }
            }
            if (slot > 0)
            {
                ArrangeCurrentSheet();
            }
            sourceModel = root;
            geometry = rootGeometry;
            manufacturing = rootManufacturing;
            currentBodyGroup = null;
            currentBodyRegion = null;
            sheetDocument.ActivateSheet(firstSheet);
            var sheetNames = (string[])sheetDocument.GetSheetNames();
            result.SheetNames = sheetNames;
            for (int index = 0; index < sheetNames.Length; index++)
            {
                sheetDocument.ActivateSheet(sheetNames[index]);
                var frame = (View)sheetDocument.GetFirstView();
                var views = new List<View>();
                for (var view = frame.GetNextView() as View; view != null; view = view.GetNextView() as View)
                {
                    views.Add(view);
                }
                double sheetScale = views.Count == 0 ? 1 : views.GroupBy(view => view.ScaleDecimal).OrderByDescending(group => group.Count()).First().Key;
                ((Sheet)sheetDocument.GetCurrentSheet()).SetScale(sheetScale >= 1 ? sheetScale : 1,
                    sheetScale >= 1 ? 1 : 1 / sheetScale, false, false);
                foreach (Note note in frame.GetNotes() as object[] ?? new object[0])
                {
                    if (note.GetName() == "DSTU_Scale")
                    {
                        note.SetText(ManufacturingScale(sheetScale));
                    }
                    if (note.GetName() == "DSTU_SheetNumber")
                    {
                        note.SetText((index + 1).ToString(CultureInfo.InvariantCulture));
                    }
                    if (note.GetName() == "DSTU_SheetCount")
                    {
                        note.SetText(sheetNames.Length.ToString(CultureInfo.InvariantCulture));
                    }
                }
            }
            sheetDocument.ActivateSheet(firstSheet);
        }

        private void TubeBodyViews(WeldmentItem item, double top, string label)
        {
            currentBodyRight = item.LongDirection;
            currentBodyUp = item.UpDirection;
            currentBodyProfile = false;
            double mainWidth = item.StandardProfile ? sheetWidth - 2 * StockTableLeft : BodyMainWidth;
            var main = MakeView(item.SideView, StockTableLeft + mainWidth / 2, top - BodyTubeOffset,
                mainWidth, BodyMainHeight, 0.5, false);
            double actualLength = BodyViewExtent(main, 0) * 1000;
            if (item.LengthMm.HasValue && Math.Abs(actualLength - item.LengthMm.Value) > StockDimensionToleranceMm)
            {
                throw new InvalidOperationException("Body manufacturing view is not aligned to its stock length: " + item.Group
                    + "; cut-list=" + item.LengthMm + "; actual=" + actualLength + "; matrix=" + string.Join(",", main.Matrix));
            }
            Overall(main, 0, "top", "stock-cut-length");
            BodyScaleCaption(main, top - BodyScaleCaptionOffset);
            foreach (var group in ProfilePlanner.InclinedEdges(geometry, main.Matrix).GroupBy(edge =>
            {
                var direction = ProjectDirection(edge.A, edge.B, main.Matrix);
                return Math.Round(Math.Atan2(Math.Abs(direction[1]), Math.Abs(direction[0])), 6);
            }))
            {
                InclinedAngle(main, group.First(), 1, group.Key, 0);
            }
            HoleDimensions(main);
            if (item.StandardProfile)
            {
                return;
            }
            string profile = item.Description + "|" + item.Material;
            if (!completedProfiles.ContainsKey(profile))
            {
                currentBodyRight = BodyViewFrame.Cross(item.UpDirection, item.LongDirection);
                currentBodyUp = item.UpDirection;
                currentBodyProfile = true;
                var end = MakeView(item.EndView, sheetWidth - 0.044, top - BodyTubeOffset, BodyProfileWidth, BodyProfileHeight, 2, false);
                var specifiedProfile = WeldmentData.RectangularProfile(item.Description);
                if (specifiedProfile != null)
                {
                    var actualProfile = new[] { BodyViewExtent(end, 0) * 1000, BodyViewExtent(end, 1) * 1000 }.OrderBy(value => value).ToArray();
                    var expectedProfile = specifiedProfile.Take(2).OrderBy(value => value).ToArray();
                    if (actualProfile.Where((value, index) => Math.Abs(value - expectedProfile[index]) > StockDimensionToleranceMm).Any())
                    {
                        throw new InvalidOperationException("The selected tube profile view disagrees with its cut-list designation: " + item.Description
                            + "; actual=" + string.Join("×", actualProfile));
                    }
                }
                Overall(end, 0, "bottom", "tube-profile-width");
                Overall(end, 1, "left", "tube-profile-height");
                TubeWallDimension(end, specifiedProfile == null ? (double?)null : specifiedProfile[2]);
                BodyScaleCaption(end, top - BodyScaleCaptionOffset);
                completedProfiles.Add(profile, label);
            }
            else
            {
                ManufacturingNote("Профіль —\nдив. поз. " + completedProfiles[profile], sheetWidth - 0.065, top - BodyTubeOffset);
            }
            currentBodyProfile = false;
        }

        private double BodyViewExtent(Context context, int axis)
        {
            var direction = BodyViewFrame.Unit(Enumerable.Range(0, 3).Select(index => context.Matrix[index * 3 + axis]).ToArray());
            var low = ExactBounds.Point(sourceModel, direction, false, geometry.NativeBodies);
            var high = ExactBounds.Point(sourceModel, direction, true, geometry.NativeBodies);
            return Math.Abs(BodyViewFrame.Dot(high.Zip(low, (last, first) => last - first).ToArray(), direction));
        }

        private void TubeWallDimension(Context context, double? specifiedThickness)
        {
            var normal = Enumerable.Range(0, 3).Select(axis => context.Matrix[axis * 3 + 2]).ToArray();
            var face = geometry.Planes.Where(plane => Math.Abs(BodyViewFrame.Dot(BodyViewFrame.Unit(plane.Normal), normal)) > 0.5)
                .OrderByDescending(plane => Math.Abs(BodyViewFrame.Dot(BodyViewFrame.Unit(plane.Normal), normal))).FirstOrDefault();
            if (face == null)
            {
                throw new InvalidOperationException("No analytic tube end face is available for its wall dimension.");
            }
            var loops = (face.NativeFace.GetLoops() as object[] ?? new object[0]).Cast<Loop2>().Select(loop => new
            {
                Outer = loop.IsOuter(),
                Points = (loop.GetEdges() as object[] ?? new object[0]).Cast<Edge>().Select(Geometry.ReadEdge)
                    .SelectMany(edge => new[] { edge.A, edge.B }).Where(point => point != null).ToArray()
            }).Where(loop => loop.Points.Length > 0).ToArray();
            var outside = loops.FirstOrDefault(loop => loop.Outer);
            var inside = loops.FirstOrDefault(loop => !loop.Outer);
            if (outside == null || inside == null)
            {
                throw new InvalidOperationException("A hollow tube profile must contain both an outer and an inner loop.");
            }
            var a = outside.Points.OrderByDescending(point => Transform(point, context.Matrix)[0]).First();
            var b = inside.Points.OrderByDescending(point => Transform(point, context.Matrix)[0])
                .ThenBy(point => Math.Abs(Transform(point, context.Matrix)[1] - Transform(a, context.Matrix)[1])).First();
            double thickness = Math.Abs(Transform(a, context.Matrix)[0] - Transform(b, context.Matrix)[0]) * 1000 / context.View.ScaleDecimal;
            if (specifiedThickness.HasValue && Math.Abs(thickness - specifiedThickness.Value) > StockDimensionToleranceMm)
            {
                throw new InvalidOperationException("The tube wall disagrees with its cut-list designation: " + currentBodyGroup
                    + "; specified=" + specifiedThickness + "; actual=" + thickness);
            }
            DerivedLinear(context, a, b, 0, "top", "tube-wall-thickness", 1,
                "tube-wall|" + currentBodyGroup, false);
        }

        private void SheetBodyViews(WeldmentItem item, double top)
        {
            currentBodyRight = item.LongDirection;
            currentBodyUp = item.UpDirection;
            currentBodyProfile = false;
            var main = MakeView(item.SideView, StockTableLeft + BodyMainWidth / 2, top - BodyMainOffset,
                BodyMainWidth, BodyMainHeight, 1, false);
            ProfileDimensions(main);
            Overall(main, 1, "right", "body-profile-height");
            BodyScaleCaption(main, top - BodyScaleCaptionOffset, true);
            currentBodyUp = BodyViewFrame.Cross(item.LongDirection, item.UpDirection);
            var side = MakeView(item.PlanView, StockTableLeft + BodyMainWidth / 2, top - BodySideOffset,
                BodyMainWidth, BodySideHeight, 1, false);
            BodyScaleCaption(side, top - BodySideCaptionOffset, true);
            if (!item.ThicknessMm.HasValue || BodyViewExtent(side, 1) * 1000 > item.ThicknessMm.Value + StockDimensionToleranceMm)
            {
                Overall(side, 1, "right", "body-bend-envelope");
            }
            var visible = (side.View.GetVisibleComponents() as object[] ?? new object[0]).Cast<Component2>()
                .SelectMany(component => (side.View.GetVisibleEntities2(component, VisibleEdges) as object[] ?? new object[0]).Cast<Edge>())
                .Select(Geometry.ReadEdge).Where(edge => edge.Kind == "line" && edge.A != null && edge.B != null
                    && Geometry.Distance(edge.A, edge.B) > MinimumBendEdgeLength).Where(edge =>
                    {
                        var delta = ProjectDirection(edge.A, edge.B, side.Matrix);
                        return Math.Abs(delta[0]) > Geometry.ToleranceMetres && Math.Abs(delta[1]) > Geometry.ToleranceMetres;
                    });
            foreach (var group in visible.GroupBy(edge =>
            {
                var delta = ProjectDirection(edge.A, edge.B, side.Matrix);
                return Math.Round(Math.Atan2(Math.Min(Math.Abs(delta[0]), Math.Abs(delta[1])), Math.Max(Math.Abs(delta[0]), Math.Abs(delta[1]))), 6);
            }))
            {
                InclinedAngle(side, group.First(), 1, group.Key);
            }
            if (item.ThicknessMm.HasValue)
            {
                var normal = BodyViewFrame.Unit(geometry.FaceNormal);
                var pair = geometry.Planes.Where(first => Math.Abs(BodyViewFrame.Dot(first.Normal, normal)) > Geometry.AxisCosine)
                    .SelectMany(first => geometry.Planes.Where(second => second != first
                    && Math.Abs(Math.Abs(BodyViewFrame.Dot(first.Normal, second.Normal)) - 1) < Geometry.ToleranceMetres
                    && Math.Abs(Math.Abs(BodyViewFrame.Dot(second.Origin.Zip(first.Origin, (b, a) => b - a).ToArray(), normal)) * 1000 - item.ThicknessMm.Value) < MeasurementTolerance * 1000)
                    .Select(second => new[] { first, second })).OrderByDescending(planes => Math.Min(planes[0].Area, planes[1].Area)).FirstOrDefault();
                if (pair != null)
                {
                    var box = (double[])pair[0].NativeFace.GetBox();
                    var closest = (double[])pair[0].NativeFace.GetClosestPointOn((box[0] + box[3]) / 2, (box[1] + box[4]) / 2, (box[2] + box[5]) / 2);
                    var a = closest.Take(3).ToArray();
                    var b = a.Zip(normal, (value, n) => value + n * BodyViewFrame.Dot(pair[1].Origin.Zip(pair[0].Origin, (last, first) => last - first).ToArray(), normal)).ToArray();
                    int axis = Math.Abs(BodyViewFrame.Dot(normal, Enumerable.Range(0, 3).Select(index => side.Matrix[index * 3]).ToArray())) > Geometry.AxisCosine ? 0 : 1;
                    DerivedLinear(side, a, b, axis, "left", "body-sheet-thickness", 1, "sheet-thickness|" + currentBodyGroup, false);
                }
            }
        }
    }
}
