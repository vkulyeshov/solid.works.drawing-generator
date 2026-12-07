using System;
using System.Linq;
using System.Collections.Generic;
using SemanticDrawings;

public static class PlannerTests
{
    private static int checks;
    private static readonly double[] Identity =
    {
        1,
        0,
        0,
        0,
        1,
        0,
        0,
        0,
        1,
        0,
        0,
        0,
        1,
        0,
        0,
        0
    };
    private static void Check(bool valid, string message)
    {
        checks++;
        if (!valid)
        {
            throw new Exception(message);
        }
    }

    private static double[] P(double x, double y)
    {
        return new[]
        {
            x / 1000,
            y / 1000,
            0
        };
    }

    private static EdgeGeometry Line(double x1, double y1, double x2, double y2)
    {
        return new EdgeGeometry
        {
            Kind = "line",
            A = P(x1, y1),
            B = P(x2, y2)
        };
    }

    private static BoundaryGeometry Slot(double x)
    {
        return new BoundaryGeometry
        {
            Edges = new List<EdgeGeometry>
            {
                Line(x - 5.5, -35, x - 5.5, 35),
                Line(x + 5.5, -35, x + 5.5, 35),
                new EdgeGeometry
                {
                    Kind = "circle",
                    A = P(x - 5.5, -35),
                    B = P(x + 5.5, -35),
                    Center = P(x, -35),
                    Radius = 0.0055
                },
                new EdgeGeometry
                {
                    Kind = "circle",
                    A = P(x - 5.5, 35),
                    B = P(x + 5.5, 35),
                    Center = P(x, 35),
                    Radius = 0.0055
                }
            }
        };
    }

    private static void SlotDimensions()
    {
        var part = new PartGeometry
        {
            Boundaries = new List<BoundaryGeometry>
            {
                Slot(-57.5),
                Slot(57.5)
            }
        };
        var spans = ProfilePlanner.Build(part, Identity);
        var width = spans.Single(span => span.Role == "slot-width");
        var length = spans.Single(span => span.Role == "slot-length");
        var pitch = spans.Single(span => span.Role == "slot-pitch");
        Check(width.Count == 2 && width.Internal, "Identical slots must share one width dimension inside the opening.");
        Check(Math.Abs(Geometry.Distance(width.A, width.B) - 0.011) < 1e-10, "Slot width must measure the two straight walls.");
        Check(Math.Abs(Geometry.Distance(length.A, length.B) + length.ArcExtra - 0.081) < 1e-10, "Slot length includes both semicircular ends.");
        Check(Math.Abs(Geometry.Distance(pitch.A, pitch.B) - 0.115) < 1e-10, "Repeated slots retain their centre pitch.");
        var top = Slot(0);
        var bottom = Slot(0);
        foreach (var edge in top.Edges)
        {
            foreach (var point in new[]
            {
                edge.A,
                edge.B,
                edge.Center
            }.Where(point => point != null))
            {
                point[1] += 0.100;
            }
        }

        foreach (var edge in bottom.Edges)
        {
            foreach (var point in new[]
            {
                edge.A,
                edge.B,
                edge.Center
            }.Where(point => point != null))
            {
                point[1] -= 0.100;
            }
        }

        var axial = ProfilePlanner.Build(new PartGeometry { Boundaries = new List<BoundaryGeometry> { top, bottom } }, Identity).Single(span => span.Role == "slot-pitch");
        Check(axial.Axis == 1 && Math.Abs(Geometry.Distance(axial.A, axial.B) - 0.200) < 1e-10, "Slots arranged along their own axes retain a nonzero centre pitch.");
    }

    private static void VirtualCorners()
    {
        var contour = new BoundaryGeometry
        {
            Outer = true,
            Edges = new List<EdgeGeometry>
            {
                Line(-30, -10, 28, -10),
                Line(28, -10, 30, -8),
                Line(30, -8, 30, 35),
                new EdgeGeometry
                {
                    Kind = "circle",
                    A = P(30, 35),
                    B = P(25, 40),
                    Center = P(25, 35),
                    Radius = 0.005
                },
                Line(25, 40, -30, 40),
                Line(-30, 40, -30, -10)
            }
        };
        var part = new PartGeometry
        {
            Boundaries = new List<BoundaryGeometry>
            {
                contour
            }
        };
        var corners = ProfilePlanner.Corners(part, Identity);
        Check(corners.Count == 2, "Find both the fillet and the chamfer.");
        Check(corners.Any(corner => Geometry.Distance(corner.Point, P(30, 40)) < 1e-10), "The top width uses the virtual sharp corner, not the arc tangent.");
        Check(corners.Any(corner => corner.Chamfer && Math.Abs(corner.Size - 0.002) < 1e-10), "Measure chamfer size from its actual legs.");
        Check(!ProfilePlanner.InclinedEdges(part, Identity).Any(), "A 45-degree corner chamfer must not become a full inclined profile edge.");
    }

    private static void AxialFlats()
    {
        var part = new PartGeometry
        {
            Axis = 0,
            AxisOrigin = new double[3]
        };
        foreach (var range in new[]
        {
            new[]
            {
                0.0,
                0.138,
                0.015
            },
            new[]
            {
                0.150,
                0.1565,
                0.010
            }
        }

        )
        {
            foreach (int sign in new[]
            {
                -1,
                1
            }

            )
            {
                part.Planes.Add(new PlaneGeometry { Normal = new double[] { 0, sign, 0 }, Origin = new[] { 0.0, sign * range[2], 0.0 }, Edges = new List<EdgeGeometry> { new EdgeGeometry { A = new[] { range[0], sign * range[2], 0 }, B = new[] { range[1], sign * range[2], 0 } } } });
            }
        }

        var sections = AxialSections.Build(part);
        Check(sections.Count == 2, "Two different axial flat features require two local sections.");
        Check(Math.Abs(sections[0].Width - 0.030) < 1e-10 && Math.Abs(sections[1].Width - 0.020) < 1e-10, "Across-flats sizes come from opposing support planes.");
        Check(Math.Abs(sections[0].Station - 0.069) < 1e-10, "Place a section inside its feature interval.");
    }

    private static void RepeatedCircularFeatures()
    {
        var cylinders = new List<CylinderGeometry>();
        const int count = 11;
        const double pitchRadius = 0.028173;
        for (int index = 0; index < count; index++)
        {
            double angle = 2 * Math.PI * index / count;
            cylinders.Add(new CylinderGeometry { Direction = 2, Radius = 0.0051435, Origin = new[] { pitchRadius * Math.Cos(angle), pitchRadius * Math.Sin(angle), 0.0 } });
        }

        var pattern = CircularPatterns.Find(cylinders, 2, new double[3]);
        Check(pattern != null && pattern.Count == count, "Recognize repeated tooth-pocket arcs without a filename rule.");
        Check(Math.Abs(pattern.PitchRadius - pitchRadius) < 1e-10, "Pattern diameter measures the actual feature centres.");
        cylinders[0].Origin[0] += 0.001;
        Check(CircularPatterns.Find(cylinders, 2, new double[3]) == null, "A nonuniform pattern must not receive an equal-spacing annotation.");
    }

    private static void LayoutAndPaper()
    {
        var quarterTurn = new double[]
        {
            0,
            1,
            0,
            -1,
            0,
            0,
            0,
            0,
            1,
            0,
            0,
            0,
            1,
            0,
            0,
            0
        };
        Check(Geometry.SketchAxis(quarterTurn, 0) == 1 && Geometry.SketchAxis(quarterTurn, 1) == 0, "Rotated view sketches map paper axes to their local dimension commands.");
        Check(string.Join(",", SheetPlan.Candidates("auto").Select(sheet => sheet.Name)) == "A4,A3,A2,A1", "Automatic formats grow from A4 to A1.");
        Check(SheetPlan.Candidates("A3").Single().Name == "A3", "Explicit paper selection cannot silently change format.");
        Check(NativeLayout.SegmentHits(new[] { -1.0, 0.5, 2.0, 0.5 }, new[] { 0.0, 0.0, 1.0, 1.0 }), "Reject a dimension line through another view.");
        Check(!NativeLayout.SegmentHits(new[] { -1.0, 2.0, 2.0, 2.0 }, new[] { 0.0, 0.0, 1.0, 1.0 }), "A separated dimension line is valid.");
        Check(!NativeLayout.Overlap(new[] { 0.0, 0.0, 1.0, 1.0 }, new[] { 1.1, 0.0, 2.0, 1.0 }, 0.01), "Separated native labels remain valid.");
        Check(NativeLayout.ParallelBaselinesOverlap(new[] { 0.0, 0.0, 0.110, 0.0 }, new[] { 0.080, 0.0, 0.134, 0.0 }, 0.0045), "Overlapping dimension baselines must use different rows.");
        Check(!NativeLayout.ParallelBaselinesOverlap(new[] { 0.0, 0.0, 0.110, 0.0 }, new[] { 0.080, 0.008, 0.134, 0.008 }, 0.0045), "Separate dimension rows are valid.");
    }

    private static void GearGeometryPlanning()
    {
        foreach (int count in new[] { 7, 11, 44 })
        {
            var geometry = new PartGeometry { Family = "gear", Axis = 2, AxisOrigin = new double[3] };
            var boundary = new BoundaryGeometry { Outer = true };
            const double pitch = 0.02817388224413926;
            const double pocket = 0.005143499922752379;
            const double faceRadius = 0.028;
            const double tipRadius = 0.03179514198116829;
            const double thickness = 0.006;
            const double sideAngle = Math.PI / 18;
            double tipStation = thickness / 2 - (tipRadius - faceRadius) * Math.Tan(sideAngle);
            for (int index = 0; index < count; index++)
            {
                double angle = 2 * Math.PI * index / count;
                boundary.Edges.Add(new EdgeGeometry { Kind = "circle", Radius = pocket, Center = new[] { pitch * Math.Cos(angle), pitch * Math.Sin(angle), 0.0 } });
                foreach (int side in new[] { -1, 1 })
                {
                    var cone = new ConeGeometry { Axis = new[] { 0.0, 0.0, (double)side }, HalfAngle = Math.PI / 2 - sideAngle };
                    cone.Edges.Add(new EdgeGeometry { Kind = "circle", Radius = faceRadius, Center = new[] { 0.0, 0.0, side * thickness / 2 }, Axis = new[] { 0.0, 0.0, 1.0 } });
                    cone.Edges.Add(new EdgeGeometry { Kind = "circle", Radius = tipRadius, Center = new[] { 0.0, 0.0, side * tipStation }, Axis = new[] { 0.0, 0.0, 1.0 }, A = new[] { tipRadius * Math.Cos(angle), tipRadius * Math.Sin(angle), side * tipStation }, B = new[] { tipRadius * Math.Cos(angle + 0.02), tipRadius * Math.Sin(angle + 0.02), side * tipStation } });
                    geometry.Cones.Add(cone);
                }
            }

            geometry.Boundaries.Add(boundary);
            var plan = GearPlanner.Build(geometry);
            Check(plan != null && plan.Pockets.Count == count, "Gear planning uses repeated geometry rather than a filename or fixed tooth count.");
            Check(Math.Abs(plan.RootRadius * 2 - 0.04606076464277376) < 1e-10, "The tooth root diameter is derived from the unrounded pocket centre radius and pocket radius.");
            Check(Math.Abs(plan.Pockets.FeatureRadius * 2 - 0.010286999845504758) < 1e-10, "Pocket diameter doubles the original geometry value, not a rounded radius label.");
            Check(plan.Bevel != null && plan.Bevel.Count == count && Math.Abs(plan.Bevel.IncludedAngle - Math.PI / 9) < 1e-10, "Repeated opposed conical tooth faces define their included bevel angle.");
            Check(Math.Abs(plan.Bevel.LowFace.Radius * 2 - 0.056) < 1e-10, "The bevel boundary diameter is a separate geometric feature, not the pocket-centre circle.");
            GearPlanner.OrientSection(geometry, plan, Identity);
            Check(Math.Abs(plan.Bevel.RadialDirection[1]) >= Math.Cos(Math.PI / count + 0.02), "A gear section uses a real tooth near the top or bottom, clear of bore-width witness lines.");
            foreach (int axis in new[] { 0, 1 })
            {
                var json = new System.Web.Script.Serialization.JavaScriptSerializer();
                var rotated = json.Deserialize<PartGeometry>(json.Serialize(geometry));
                Action<double[]> swapAxis = point =>
                {
                    if (point != null)
                    {
                        double previous = point[axis];
                        point[axis] = point[2];
                        point[2] = previous;
                    }
                };
                swapAxis(rotated.AxisOrigin);
                foreach (var cone in rotated.Cones)
                {
                    swapAxis(cone.Origin);
                    swapAxis(cone.Axis);
                }

                foreach (var edge in rotated.Boundaries.SelectMany(loop => loop.Edges).Concat(rotated.Cones.SelectMany(cone => cone.Edges)))
                {
                    swapAxis(edge.A);
                    swapAxis(edge.B);
                    swapAxis(edge.Center);
                    swapAxis(edge.Axis);
                }

                rotated.Axis = axis;
                var rotatedPlan = GearPlanner.Build(rotated);
                Check(rotatedPlan != null && rotatedPlan.Bevel != null && Math.Abs(rotatedPlan.RootRadius - plan.RootRadius) < 1e-10 && Math.Abs(rotatedPlan.Bevel.IncludedAngle - plan.Bevel.IncludedAngle) < 1e-10, "Gear recognition and bevel measurements do not depend on the global part axis.");
            }

            geometry.Cones.RemoveAll(cone => cone.Axis[2] > 0);
            Check(GearPlanner.Build(geometry).Bevel == null, "A single conical side cannot invent an opposed bevel angle.");
        }
    }

    private static void ProgressReaderLock()
    {
        string path = System.IO.Path.GetTempFileName();
        try
        {
            using (var reader = System.IO.File.Open(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.None))
            {
                Check(!Runner.WriteProgressMirror(path, "progress"), "An exclusive progress reader must not fail the CAD job.");
            }

            Check(Runner.WriteProgressMirror(path, "progress resumed"), "Progress resumes after the reader releases its lock.");
        }
        finally
        {
            System.IO.File.Delete(path);
        }
    }

    private static void CentreLineClearance()
    {
        var vertical = new[] { 0.100, 0.100, 0.100, 0.200 };
        Check(NativeLayout.CoincidesWithCentreLine(new[] { 0.100, 0.130, 0.100, 0.230 }, vertical), "A diameter leader must not cover a vertical centre line.");
        Check(NativeLayout.CoincidesWithCentreLine(new[] { 0.1005, 0.180, 0.1005, 0.140 }, vertical), "Near-parallel overlapping leaders need clearance in either direction.");
        Check(!NativeLayout.CoincidesWithCentreLine(new[] { 0.103, 0.130, 0.103, 0.230 }, vertical), "A leader shifted sideways clears the centre line.");
        Check(!NativeLayout.CoincidesWithCentreLine(new[] { 0.050, 0.150, 0.150, 0.150 }, vertical), "A perpendicular crossing is not collinear overlap.");
        Check(!NativeLayout.CoincidesWithCentreLine(new[] { 0.100, 0.201, 0.100, 0.230 }, vertical), "Separated collinear segments do not overlap.");
        Check(!NativeLayout.CoincidesWithCentreLine(new[] { 0.100, 0.199, 0.100, 0.230 }, vertical), "A short arrowhead or witness intersection does not trigger relocation.");
        Check(NativeLayout.CoincidesWithCentreLine(new[] { 0.020, 0.020, 0.080, 0.080 }, new[] { 0.0, 0.0, 0.100, 0.100 }), "Inclined centre lines are protected too.");
        Check(!NativeLayout.CoincidesWithCentreLine(new[] { 0.120, 0.230, 0.100, 0.140 }, vertical), "An inclined diameter leader may cross its circular datum centre.");
    }

    private static void DesignationFiltering()
    {
        var naming = new ModelNaming();
        Check(naming.HasDesignation("14.01-00.000 СК Роздаточний вал.SLDASM"), "A numeric assembly designation is accepted.");
        Check(naming.HasDesignation("2-7 Plate.SLDPRT") && naming.HasDesignation("123456 Plate.SLDPRT") && naming.HasDesignation("4_5.6-7 Plate.SLDPRT"), "The default filter does not assume a fixed designation format.");
        Check(!naming.HasDesignation("Підшипник UCP206.SLDPRT") && !naming.HasDesignation("Bolt M12.SLDPRT") && !naming.HasDesignation("Nut 14.01-00.000.SLDPRT"), "Digits elsewhere in a filename do not make a designation prefix.");
        Check(new ModelNaming(@"^\d{3}-\d{2}\s").HasDesignation("123-45 Plate.SLDPRT") && !new ModelNaming(@"^\d{3}-\d{2}\s").HasDesignation("14.01-00.001 Plate.SLDPRT"), "A caller can override the designation pattern.");
        Check(ModelNaming.Prefix("123-45.6 Plate.SLDPRT") == "123-45.6", "Dependency matching accepts variable numeric designation formats.");
        Check(ModelNaming.Prefix("15.01-00.000 СК Роздаточний вал") == "15.01-00.000" && ModelNaming.Prefix("123-45.6") == "123-45.6", "Designation dots are preserved when the caller already removed the native file extension.");
        var items = AssemblyInventory.GroupMissing(new[]
        {
            new StandardProduct { Name = "Bolt M6", Path = @"C:\missing\Bolt M6.SLDPRT", Configuration = "Default", Quantity = 1, Missing = true },
            new StandardProduct { Name = "Bolt M6", Path = @"c:\missing\bolt m6.sldprt", Configuration = "Default", Quantity = 2, Missing = true },
            new StandardProduct { Name = "Bolt M6", Path = @"C:\missing\Bolt M6.SLDPRT", Configuration = "Long", Quantity = 1, Missing = true },
            new StandardProduct { Name = "Available nut", Path = @"C:\Models\Nut.SLDPRT", Quantity = 1, Missing = false }
        });
        Check(items.Length == 2 && items.Single(item => item.Configuration == "Default").Quantity == 3, "Missing component quantities are grouped case-insensitively without losing configuration variants.");
    }

    private static void StandardProductsDoNotStartCad()
    {
        string folder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SemanticNamingTest_" + Guid.NewGuid().ToString("N"));
        string input = System.IO.Path.Combine(folder, "input");
        string output = System.IO.Path.Combine(folder, "output");
        System.IO.Directory.CreateDirectory(input);
        try
        {
            System.IO.File.WriteAllText(System.IO.Path.Combine(input, "Nut M12.SLDPRT"), "This is deliberately not a CAD document.");
            System.IO.File.WriteAllText(System.IO.Path.Combine(input, "Bearing UCP206.SLDPRT"), "This document must never be opened in CAD.");
            System.IO.File.WriteAllText(System.IO.Path.Combine(input, "~$123 Locked.SLDPRT"), "SolidWorks lock file.");
            int exitCode = Runner.Run(input, output, folder, "auto", "", false, false, false, 30);
            var json = new System.Web.Script.Serialization.JavaScriptSerializer();
            var state = json.Deserialize<RunState>(System.IO.File.ReadAllText(System.IO.Path.Combine(output, "generation-state.json")));
            Check(exitCode == 0 && state.Jobs.Count == 2 && state.Jobs.Values.All(job => job.Status == "SKIPPED"), "Non-designated jobs are skipped successfully and lock files are ignored.");
            Check(!System.IO.Directory.Exists(System.IO.Path.Combine(output, "Drawings")) && !System.IO.File.ReadAllText(System.IO.Path.Combine(output, "generation.log")).Contains("starting dedicated SolidWorks"), "A standard-product-only queue neither creates drawings nor starts SolidWorks.");
            Check(System.IO.File.Exists(System.IO.Path.Combine(output, "Models", "Nut M12.SLDPRT")), "Standard models remain in the snapshot for parent assembly views.");
        }
        finally
        {
            // This exact test-owned directory is created above with a unique name.
            System.IO.Directory.Delete(folder, true);
        }
    }

    private static void ProjectedAxisPlacement()
    {
        var bounds = new[] { -0.02, -0.003, 0.02, 0.003 };
        var horizontal = PresentationGeometry.AxisLine(bounds, new double[2], new[] { 1.0, 0.0 });
        Check(Math.Abs(horizontal[0] + 0.023) < 1e-10 && Math.Abs(horizontal[2] - 0.023) < 1e-10 && horizontal[1] == 0 && horizontal[3] == 0, "A longitudinal axis follows its actual horizontal projection.");
        var vertical = PresentationGeometry.AxisLine(bounds, new[] { 0.0, -0.003 }, new[] { 0.0, 1.0 });
        Check(vertical[0] == 0 && vertical[2] == 0 && Math.Abs(vertical[1] + 0.006) < 1e-10 && Math.Abs(vertical[3] - 0.006) < 1e-10, "A vertical rotation axis does not create a horizontal line along a section face.");
        var inclined = PresentationGeometry.AxisLine(bounds, new double[2], new[] { 1.0, 1.0 });
        Check(Math.Abs(inclined[0] - inclined[1]) < 1e-10 && Math.Abs(inclined[2] - inclined[3]) < 1e-10, "An inclined axis remains collinear with the projected model axis.");
        Check(PresentationGeometry.AxisLine(bounds, new[] { 0.03, 0.0 }, new[] { 0.0, 1.0 }) == null && PresentationGeometry.AxisLine(bounds, new double[2], new double[2]) == null, "An axis outside the view or normal to the sheet is not represented by an invented line.");
    }

    public static int Run()
    {
        LauncherOptions();
        InstalledBomResources();
        FlatBoreCompleteness();
        FreeSheetPlanning();
        SlotDimensions();
        VirtualCorners();
        AxialFlats();
        RepeatedCircularFeatures();
        LayoutAndPaper();
        ProgressReaderLock();
        DesignationFiltering();
        StandardProductsDoNotStartCad();
        CentreLineClearance();
        GearGeometryPlanning();
        ProjectedAxisPlacement();
        Console.WriteLine("Passed " + checks + " geometry and layout checks. SolidWorks was not started.");
        return checks;
    }

    private static void InstalledBomResources()
    {
        string root = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SemanticBomResourceTests_" + Guid.NewGuid().ToString("N"));
        string oldDirectory = System.Environment.CurrentDirectory;
        try
        {
            string installation = System.IO.Path.Combine(root, "SolidWorks installation");
            string template = System.IO.Path.Combine(installation, "lang", "english", "bom-standard.sldbomtbt");
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(template));
            System.IO.File.WriteAllText(template, "Resource path fixture; not a native BOM template.");
            Check(SolidWorksResources.BomTemplatePath(installation + "\\") == template, "The installed BOM template is resolved from the CAD installation directory.");
            Check(SolidWorksResources.BomTemplatePath(System.IO.Path.Combine(installation, "SLDWORKS.exe")) == template, "A CAD executable filename can also identify the installation directory.");
            string cache = System.IO.Path.Combine(root, "build", "runtime");
            System.IO.Directory.CreateDirectory(cache);
            System.IO.File.WriteAllText(System.IO.Path.Combine(cache, "SolidWorks.Interop.sldworks.dll"), "Copied interop fixture.");
            System.Environment.CurrentDirectory = cache;
            Check(SolidWorksResources.RequireBomTemplate(installation) == template, "A launcher cache and its copied interop DLL cannot redirect installed BOM resources.");
            System.IO.File.Delete(template);
            bool missing = false;
            try
            {
                SolidWorksResources.RequireBomTemplate(installation);
            }
            catch (System.IO.FileNotFoundException error)
            {
                missing = error.FileName == template && error.Message.Contains(template);
            }
            Check(missing, "Missing BOM resources report the exact installed template before native table insertion.");
            bool empty = false;
            try
            {
                SolidWorksResources.BomTemplatePath("");
            }
            catch (ArgumentException)
            {
                empty = true;
            }
            Check(empty, "An empty CAD installation path cannot fall back to the working directory.");
        }
        finally
        {
            System.Environment.CurrentDirectory = oldDirectory;
            if (System.IO.Path.GetFullPath(root).StartsWith(System.IO.Path.GetFullPath(System.IO.Path.GetTempPath()), StringComparison.OrdinalIgnoreCase)
                && System.IO.Path.GetFileName(root).StartsWith("SemanticBomResourceTests_", StringComparison.Ordinal) && System.IO.Directory.Exists(root))
            {
                System.IO.Directory.Delete(root, true);
            }
        }
    }

    private static void LauncherOptions()
    {
        var options = LaunchOptions.Parse(new[] { @"/source:C:\drawing project", @"/input:C:\models\part.SLDPRT", @"/out:C:\results\", "/paper:a3", @"/templates:C:\formats", "/filter:ear", @"/designationpattern:^\d{2}\.", "/timeout:90", "/pdf", "/retryfailed", "/reset", @"/progress:C:\progress.log" });
        Check(options.Paper == "A3" && options.TimeoutSeconds == 90 && options.Pdf && options.RetryFailed && options.Reset, "The executable preserves the launcher's paper, timeout and switch options.");
        Check(options.InputPath == @"C:\models\part.SLDPRT" && options.OutputDirectory == @"C:\results\" && options.TemplatesDirectory == @"C:\formats", "Windows drive colons and trailing directory separators survive named-option parsing.");
        Check(options.Filter == "ear" && options.DesignationPattern == @"^\d{2}\." && options.ProgressFile == @"C:\progress.log", "Model filters and the UTF-8 progress mirror reach the runner unchanged.");
        var defaults = LaunchOptions.Parse(new[] { @"/source:C:\drawing project", "/compileonly" });
        Check(defaults.CompileOnly && defaults.Paper == "auto" && defaults.TimeoutSeconds == 600 && !defaults.Pdf, "Compilation-only mode does not need an input model and retains normal defaults.");
        Check(defaults.OutputDirectory.StartsWith(@"C:\drawing project\build\output_") && defaults.TemplatesDirectory == @"C:\drawing project\templates", "Default output and templates belong to the project rather than the temporary executable folder.");
        var invalid = new[] { new[] { "/compileonly", "/paper:A5" }, new[] { "/compileonly", "/timeout:29" }, new[] { "/compileonly", "/timeout:3601" }, new[] { "/compileonly", "/paper:A4", "/paper:A3" }, new[] { "/compileonly", "/unknown:value" }, new[] { "/compileonly", "/pdf:0" }, new string[0] };
        int rejected = 0;
        foreach (var arguments in invalid)
        {
            try
            {
                LaunchOptions.Parse(arguments);
            }
            catch (ArgumentException)
            {
                rejected++;
            }
        }
        Check(rejected == invalid.Length, "Invalid launch arguments are rejected before starting CAD.");
    }

    private static void FlatBoreCompleteness()
    {
        var loop = new BoundaryGeometry { Edges = new List<EdgeGeometry> { Line(-12, -10.05, 12, -10.05), Line(-12, 10.05, 12, 10.05), new EdgeGeometry { Kind = "circle", Radius = 0.01505, Center = P(0, 0) } } };
        var spans = ProfilePlanner.OpposedFlats(loop, Identity).ToArray();
        Check(spans.Length == 1 && spans[0].Axis == 1 && Math.Abs(Geometry.Distance(spans[0].A, spans[0].B) - 0.0201) < 1e-10, "A circular bore with two flats needs the across-flats size in addition to its diameter.");
        loop.Edges.RemoveAt(1);
        Check(!ProfilePlanner.OpposedFlats(loop, Identity).Any(), "A single flat must not be paired with an invented opposite flat.");
        var rectangle = new BoundaryGeometry { Outer = true, Edges = new List<EdgeGeometry> { Line(-20, -10, 20, -10), Line(20, -10, 20, 10), Line(20, 10, -20, 10), Line(-20, 10, -20, -10) } };
        var part = new PartGeometry { Boundaries = new List<BoundaryGeometry> { rectangle } };
        Check(ProfilePlanner.SymmetryAxes(part, Identity).Count() == 2, "A symmetric contour exposes two geometric centre axes.");
        rectangle.Edges.Add(Line(2, 3, 4, 5));
        Check(!ProfilePlanner.SymmetryAxes(part, Identity).Any(), "An asymmetric feature prevents unproven symmetry axes.");
    }

    private static void FreeSheetPlanning()
    {
        var center = SheetPlan.FitViewCenter(0.336, 0.244, new[] { 0.0, 0.0, 0.100, 0.100 }, 0.420, 0.297);
        Check(center[1] + 0.050 <= 0.288 + 1e-10 && Math.Abs(center[0] - 0.336) < 1e-10, "Native outline padding is accounted for before a view is placed at the upper sheet edge.");
        bool oversized = false;
        try
        {
            SheetPlan.FitViewCenter(0.100, 0.150, new[] { 0.0, 0.0, 0.300, 0.100 }, 0.210, 0.297);
        }
        catch (SheetCapacityException)
        {
            oversized = true;
        }
        Check(oversized, "An oversized view requires a smaller scale or larger paper instead of being clamped over the frame.");
        Check(SheetPlan.InsideFrame(new[] { 0.040, 0.020, 0.190, 0.150 }, 0.420, 0.297), "The lower-left A3 area remains usable beside the title block.");
        Check(!SheetPlan.InsideFrame(new[] { 0.260, 0.020, 0.400, 0.050 }, 0.420, 0.297), "The lower-right A3 title block remains protected.");
        Check(!SheetPlan.InsideFrame(new[] { 0.040, 0.020, 0.190, 0.050 }, 0.210, 0.297), "An A4 title block occupies the entire available drawing width.");
        var lowerView = SheetPlan.FitViewCenter(0.126, 0.095, new[] { -0.070, -0.060, 0.070, 0.060 }, 0.420, 0.297);
        Check(Math.Abs(lowerView[1] - 0.095) < 1e-10, "A 1:1 lower assembly projection is not pushed upward by the unrelated right-hand title block.");
        var baseProfile = new AssemblyProfileGeometry { Normal = new[] { 0.0, 0.0, 1.0 }, Boundaries = new[] { Slot(-57.5), Slot(57.5) } };
        var mounting = AssemblyGeometry.MountingSlots(baseProfile);
        Check(Math.Abs(Geometry.Distance(mounting.Single(span => span.Role == "mounting-slot-width").A, mounting.Single(span => span.Role == "mounting-slot-width").B) - 0.011) < 1e-10, "Assembly mounting-slot width is measured from the straight walls.");
        Check(Math.Abs(Geometry.Distance(mounting.Single(span => span.Role == "mounting-slot-straight-length").A, mounting.Single(span => span.Role == "mounting-slot-straight-length").B) - 0.070) < 1e-10, "Assembly mounting-slot straight length is measured between arc centres, independently of total slot length.");
        Check(Math.Abs(Geometry.Distance(mounting.Single(span => span.Role == "mounting-slot-pitch").A, mounting.Single(span => span.Role == "mounting-slot-pitch").B) - 0.115) < 1e-10, "Assembly mounting slots retain their true centre spacing.");
        var slotWidth = mounting.Single(span => span.Role == "mounting-slot-width");
        var slotGuides = PresentationGeometry.SlotAxes(new[] { 0.0685, 0.060, 0.0 }, new[] { 0.0685, 0.130, 0.0 }, 0.0055, 0.003);
        Check(slotGuides.Length == 3 && Math.Abs(slotGuides[0][0] - 0.0685) < 1e-10 && slotGuides[0][1] < 0.060 && slotGuides[0][3] > 0.130, "The mounting-slot centre axis passes through the spacing datum and extends beyond both rounded ends.");
        Check(Math.Abs(slotGuides[1][1] - 0.060) < 1e-10 && Math.Abs(slotGuides[2][1] - 0.130) < 1e-10, "Visible transverse centre marks identify both arc-centre datums of the 70 mm straight length.");
        Check(PresentationGeometry.SlotAxes(new[] { 0.0, 0.0 }, new[] { 0.0, 0.0 }, 0.005, 0.003).Length == 0, "A degenerate slot cannot produce invalid centre-line coordinates.");
        var nestedRows = new List<DimensionRow>
        {
            new DimensionRow { Name = "overall", Tangent = 1, Low = 0.178, High = 0.262, Normal = 0.210 },
            new DimensionRow { Name = "diameter42", Tangent = 1, Low = 0.199, High = 0.241, Normal = 0.040, Diameter = true },
            new DimensionRow { Name = "diameter15", Tangent = 1, Low = 0.2125, High = 0.2275, Normal = 0.032, Diameter = true }
        };
        DimensionRows.Plan(nestedRows, new[] { 0.050, 0.168, 0.202, 0.277 });
        Check(nestedRows[2].Normal > nestedRows[1].Normal && nestedRows[1].Normal > nestedRows[0].Normal, "Nested 15, 42 and overall dimensions use progressively more distant rows on the same side.");
        Check(nestedRows.All(row => row.Side == -1 && row.Group == nestedRows[0].Group), "An isolated outer dimension joins the side used by the concentric inner dimensions.");
        var offsetThickness = new DimensionRow { Name = "underhang", Tangent = 1, Low = 0.178, High = 0.189, Normal = 0.210 };
        nestedRows.Add(offsetThickness);
        DimensionRows.Plan(nestedRows, new[] { 0.050, 0.168, 0.202, 0.277 });
        Check(offsetThickness.Group == 0 && offsetThickness.Normal == 0.210, "An offset support thickness sharing the envelope end cannot join a coaxial diameter stack.");
        Check(DimensionRows.CorrectOrder(0.015, 0.080, 0.042, 0.088, 0.0045) && !DimensionRows.CorrectOrder(0.015, 0.096, 0.042, 0.088, 0.0045), "Later collision searches cannot reverse a correctly nested dimension stack.");
        var orderedRows = new List<DimensionRow>
        {
            new DimensionRow { Name = "pitch", Tangent = 0, Low = 0.0685, High = 0.1835, Normal = 0.029 },
            new DimensionRow { Name = "overall", Tangent = 0, Low = 0.056, High = 0.196, Normal = 0.021 }
        };
        DimensionRows.Plan(orderedRows, new[] { 0.050, 0.029, 0.202, 0.161 });
        Check(orderedRows[0].Normal == 0.029 && orderedRows[1].Normal == 0.021, "Correctly nested pitch and overall rows keep their original free-space allocation.");
        var separateFeatures = new List<DimensionRow>
        {
            new DimensionRow { Name = "top", Tangent = 0, Low = -0.022, High = 0.022, Normal = 0.260 },
            new DimensionRow { Name = "overall", Tangent = 0, Low = -0.030, High = 0.030, Normal = 0.180 }
        };
        DimensionRows.Plan(separateFeatures, new[] { -0.036, 0.190, 0.036, 0.250 });
        Check(separateFeatures[0].Normal == 0.260 && separateFeatures[1].Normal == 0.180, "Ordinary profile dimensions on opposite sides are not merged into one concentric-diameter stack.");
        var sharedEnd = new List<DimensionRow>
        {
            new DimensionRow { Name = "shoulder30", Tangent = 0, Low = 0.311, High = 0.341, Normal = 0.251 },
            new DimensionRow { Name = "shoulder24", Tangent = 0, Low = 0.317, High = 0.341, Normal = 0.259 }
        };
        DimensionRows.Plan(sharedEnd, new[] { 0.067, 0.182, 0.353, 0.233 });
        Check(sharedEnd[1].Normal < sharedEnd[0].Normal && sharedEnd[1].Group == sharedEnd[0].Group, "Dimensions sharing one end datum are nested by size even when their midpoints differ.");
        var leftRows = new List<DimensionRow>
        {
            new DimensionRow { Name = "hole-location42", Tangent = 1, Low = 0.16505, High = 0.20705, Normal = 0.0608 },
            new DimensionRow { Name = "overall56", Tangent = 1, Low = 0.16505, High = 0.22105, Normal = 0.0673 }
        };
        DimensionRows.Plan(leftRows, new[] { 0.069, 0.159, 0.141, 0.227 });
        Check(leftRows[0].Normal > leftRows[1].Normal, "A hole location sharing the lower datum stays nearer than the overall height on the left side.");
        var pitchWitnesses = DimensionRows.WitnessLines(new[] { new[] { 0.0937, 0.19305, 0.0937, 0.270 }, new[] { 0.0937, 0.270, 0.2087, 0.270 } }, 0).ToArray();
        Check(pitchWitnesses.Length == 1 && NativeLayout.SegmentHits(pitchWitnesses[0], new[] { 0.08845, 0.19905, 0.10105, 0.20255 }), "A long pitch's fixed witness corridor reserves the slot-width caption area before small dimensions are placed.");
        Check(!NativeLayout.SegmentHits(pitchWitnesses[0], new[] { 0.09645, 0.19905, 0.10905, 0.20255 }), "Moving a small caption along its dimension line clears the pitch datum without extending it past the measured part.");
        Check(DimensionRows.NormalPositions(new[] { 0.210, 0.15646 }, 0, 0.002, 20).Any(at => at[1] > 0.1503 && at[1] < 0.1534 && at[0] == 0.210), "A fine normal search finds the free lane between a section marker and a detail caption while keeping the text centred.");
        var overallStroke = new[] { 0.079, 0.15646, 0.341, 0.15646 };
        Check(NativeLayout.SegmentHits(overallStroke, new[] { 0.3041, 0.15445, 0.3374, 0.16396 }) && !NativeLayout.SegmentHits(overallStroke, new[] { 0.3441, 0.15445, 0.3774, 0.16396 }), "A detail caption must clear the entire overall dimension, not merely its vertical witness line.");
        var slotPitch = mounting.Single(span => span.Role == "mounting-slot-pitch");
        Check(Math.Abs(slotWidth.A[1] - slotPitch.A[1]) >= 0.010, "The slot-width row stays away from the centre-spacing witness-line origin.");
        var supportGeometry = new PartGeometry { Bounds = new[] { -0.070, -0.075, -0.060, 0.070, 0.011, 0.060 } };
        supportGeometry.AssemblyProfiles.Add(new AssemblyProfileGeometry { ComponentKey = "base", Normal = new[] { 0.0, 1.0, 0.0 }, Boundaries = baseProfile.Boundaries });
        supportGeometry.Planes.Add(new PlaneGeometry { ComponentKey = "base", Origin = new double[3], Normal = new[] { 0.0, 1.0, 0.0 } });
        supportGeometry.Planes.Add(new PlaneGeometry { ComponentKey = "base", Origin = new[] { 0.0, -0.008, 0.0 }, Normal = new[] { 0.0, -1.0, 0.0 } });
        supportGeometry.AssemblyProfiles.Add(new AssemblyProfileGeometry { ComponentKey = "ear", Bounds = new[] { 0.036, -0.045, -0.030, 0.044, 0.011, 0.030 } });
        var projection = AssemblyGeometry.SupportProjections(supportGeometry).Single();
        Check(projection.Axis == 1 && Math.Abs(Geometry.Distance(projection.A, projection.B) - 0.011) < 1e-10, "A support projecting below the mounting plate receives a separate installation dimension even when a slot has the same nominal width.");
        var fit = new PartGeometry { Axis = 0, AxisOrigin = new double[3] };
        fit.Cylinders.Add(new CylinderGeometry { Origin = new double[3], Direction = 0, Radius = 0.021, Area = 0.0014, ComponentType = "bearing" });
        fit.Cylinders.Add(new CylinderGeometry { Origin = new double[3], Direction = 0, Radius = 0.0075, Bore = true, ComponentType = "bearing" });
        fit.Cylinders.Add(new CylinderGeometry { Origin = new double[3], Direction = 0, Radius = 0.021, Bore = true, ComponentType = "gear" });
        Check(AssemblyGeometry.MatingDiameters(fit).Select(cylinder => cylinder.Radius).SequenceEqual(new[] { 0.021, 0.0075 }), "A shared coaxial mating surface identifies the outer seat and the same component's bore without a filename rule.");
        fit.Cylinders.Last().Origin = new[] { 0.0, 0.010, 0.0 };
        Check(AssemblyGeometry.MatingDiameters(fit).Length == 0, "An equal-radius hole away from the assembly axis cannot establish a mating diameter.");
        var transmission = new PartGeometry { Axis = 0, AxisOrigin = new double[3] };
        transmission.Cylinders.Add(new CylinderGeometry { Origin = new double[3], Direction = 0, Radius = 0.042, ComponentType = "wheel" });
        foreach (var group in new[] { new[] { 15.0, 0.038, 0.005 }, new[] { 30.0, 0.04375, 0.013 } })
        {
            for (int index = 0; index < (int)group[0]; index++)
            {
                double angle = 2 * Math.PI * index / group[0];
                transmission.Cylinders.Add(new CylinderGeometry { Origin = new[] { 0.0, group[1] * Math.Cos(angle), group[1] * Math.Sin(angle) }, Direction = 0, Radius = group[2], Bore = true, ComponentType = "wheel" });
            }
        }
        var pitchPattern = AssemblyGeometry.PitchPattern(transmission);
        Check(pitchPattern != null && pitchPattern.Count == 15 && Math.Abs(pitchPattern.Radius - 0.038) < 1e-10, "A flank construction-circle pattern beyond the physical wheel cannot replace the inner tooth-pocket centre circle.");
        transmission.Cylinders[1].Origin[1] += 0.001;
        Check(AssemblyGeometry.PitchPattern(transmission) == null, "An irregular ring of concave profile arcs does not become a false transmission pitch circle.");
        var compactAssembly = new PartGeometry { Family = "assembly", Bounds = new[] { 0.0, 0.0, 0.0, 0.140, 0.084, 0.120 } };
        Check(SheetPlan.MinimumMainScale(compactAssembly) == 1, "A compact assembly does not silently fall back to unreadable half-size views after one failed layout trial.");
        var occupied = new[] { new[] { 0.025, 0.150, 0.185, 0.280 } };
        var free = SheetPlan.FindFreeBlock(0.210, 0.297, 0.120, 0.030, occupied, 0.004);
        Check(free != null && free[3] < 0.150 && free[1] >= 0.063, "Technical text uses genuine free space above the title block without covering a view.");
        Check(SheetPlan.FindFreeBlock(0.210, 0.297, 0.300, 0.030, occupied, 0.004) == null, "A text block wider than the usable sheet is rejected.");
        var candidates = NativeLayout.RemotePositions(new[] { 0.070, 0.180, 0.350, 0.235 }, new[] { 0.320, 0.250 }, 0.420, 0.297, 1).ToArray();
        Check(candidates.Length <= 120 && candidates.Any(point => point[1] < 0.120), "Bounded layout searches free lanes beyond the old 40 mm neighbourhood.");
        var label = NativeLayout.SectionTextEnvelope(0.300, 0.240, 0.0035, 1);
        Check(label[2] < 0.305 && label[1] < 0.237, "Section label protection follows its actual upper-left origin and glyph height.");
        Check(ManufacturingData.ThreadCaption("M20x1.5 machine thread stud") == "M20×1.5", "Thread callouts preserve the specified pitch without library description text.");
        Check(ManufacturingData.ThreadCaption("М12-7H") == "M12-7H" && ManufacturingData.ThreadCaption("M12") == "M12", "Thread classes are retained when supplied and are never guessed when absent.");
        Check(ManufacturingData.ThreadCaption("M20 X 1,5 – 6g6g") == "M20×1,5-6g6g", "Uppercase pitch separators and paired thread classes remain intact.");
        Check(ManufacturingData.ThreadCaption("CUSTOM12") == "", "Arbitrary library words are not mistaken for metric thread specifications.");
        var thread = new ThreadSpecification { Center = P(10, 20), Axis = new[] { 0.0, 0.0, 1.0 }, Radius = 0.005125, Caption = "M12" };
        Check(thread.Matches(new[] { 0.010, 0.020, 0.008 }, 0.005125, 2), "Thread binding ignores axial edge depth while retaining the actual drill radius.");
        Check(!thread.Matches(P(20, 20), 0.005125, 2) && !thread.Matches(P(10, 20), 0.005125, 0), "Nearby holes and perpendicular cylinders cannot inherit a thread callout.");
        var requirements = new List<string> { "Гострі крайки притупити." };
        ManufacturingData.ApplyGeneralTolerances(requirements, "");
        ManufacturingData.ApplyGeneralTolerances(requirements, null);
        Check(requirements.Count == 2 && requirements.Last() == ManufacturingData.DefaultGeneralTolerances, "Default general tolerances are appended once without replacing supplied requirements.");
        var suppliedRequirements = new List<string>();
        ManufacturingData.ApplyGeneralTolerances(suppliedRequirements, " ISO 2768-mK ");
        Check(suppliedRequirements.Single() == "ISO 2768-mK", "An explicit general tolerance specification replaces the default statement.");
        var assembly = new PartGeometry();
        assembly.Planes.Add(new PlaneGeometry { ComponentKey = "left-ear", Origin = new[] { 0.0, 0.0, -0.036 }, Normal = new[] { 0.0, 0.0, 1.0 }, Area = 0.003, FaceBounds = new[] { -0.03, 0.0, -0.036, 0.03, 0.06, -0.036 } });
        assembly.Planes.Add(new PlaneGeometry { ComponentKey = "right-ear", Origin = new[] { 0.0, 0.0, 0.036 }, Normal = new[] { 0.0, 0.0, -1.0 }, Area = 0.003, FaceBounds = new[] { -0.03, 0.0, 0.036, 0.03, 0.06, 0.036 } });
        foreach (var plane in assembly.Planes)
        {
            plane.StructuralProfile = true;
        }
        var clearances = AssemblyGeometry.Clearances(assembly);
        Check(clearances.Length == 1 && Math.Abs(Geometry.Distance(clearances[0].A, clearances[0].B) - 0.072) < 1e-10, "Assembly clearance is measured between opposed overlapping component faces.");
        assembly.Planes[1].ComponentKey = "left-ear";
        Check(AssemblyGeometry.Clearances(assembly).Length == 0, "Faces of one component are not misreported as an assembly clearance.");
        assembly.Planes[1].ComponentKey = "right-ear";
        assembly.Planes[1].StructuralProfile = false;
        Check(AssemblyGeometry.Clearances(assembly).Length == 0, "Arbitrary gaps to turned components do not become structural installation dimensions.");
    }
}
