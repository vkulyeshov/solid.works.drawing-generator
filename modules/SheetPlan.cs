using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class SheetCapacityException : Exception
    {
        public SheetCapacityException(string message) : base(message)
        {
        }
    }

    public sealed class SheetSpec
    {
        public string Name, Template;
        public int PaperCode
        {
            get
            {
                return Name == "A4" ? 7 : Name == "A3" ? 8 : Name == "A2" ? 9 : 10;
            }
        }

        public double Width, Height;
        public bool Landscape
        {
            get
            {
                return Width > Height;
            }
        }

        public double MainX
        {
            get
            {
                return Landscape ? Width * 0.36 : Width / 2;
            }
        }

        public double MainY
        {
            get
            {
                return Height * 0.65;
            }
        }

        public double MainWidth
        {
            get
            {
                return Landscape ? (Width - 0.05) * 0.58 : Width - 0.085;
            }
        }

        public double MainHeight
        {
            get
            {
                return Height * 0.42;
            }
        }
    }

    public static class SheetPlan
    {
        public static readonly double[] StandardScales = { 10, 5, 4, 2.5, 2, 1, 0.5, 0.4, 0.25, 0.2, 0.1, 0.05 };
        private const double RotationFitGain = 1.20;

        public static int BroadAssemblyFaceAxis(PartGeometry geometry)
        {
            return Enumerable.Range(0, 3).OrderBy(axis => geometry.Extent(axis)).First();
        }

        public static string SectionCaption(string caption, double viewScale, double sheetScale, bool rotated)
        {
            if (Math.Abs(viewScale - sheetScale) > Geometry.ToleranceMetres)
            {
                string ratio = viewScale >= 1 ? viewScale.ToString("0.###", CultureInfo.InvariantCulture) + ":1"
                    : "1:" + (1 / viewScale).ToString("0.###", CultureInfo.InvariantCulture);
                string nativeText = new string(caption.Where(character => !char.IsWhiteSpace(character)).ToArray());
                if (!nativeText.Contains(ratio))
                {
                    caption += " (" + ratio + ")";
                }
            }
            if (rotated)
            {
                caption += ", повернуто на 90°";
            }
            return caption;
        }

        public static bool QuarterTurnImprovesFit(double width, double height, double availableWidth, double availableHeight)
        {
            double normal = Math.Min(availableWidth / Math.Max(Geometry.ToleranceMetres, width), availableHeight / Math.Max(Geometry.ToleranceMetres, height));
            double turned = Math.Min(availableWidth / Math.Max(Geometry.ToleranceMetres, height), availableHeight / Math.Max(Geometry.ToleranceMetres, width));
            return turned > normal * RotationFitGain;
        }
        private const double BlockSearchStep = 0.008;
        public const double FrameBottom = 0.009;
        private const double TitleBlockWidth = 0.185;
        private const double TitleBlockTop = 0.063;
        private const double TitleBlockGap = 0.003;
        private const double UpperStampLeft = 0.020;
        private const double UpperStampWidth = 0.070;
        private const double UpperStampTopMargin = 0.005;
        private const double UpperStampHeight = 0.014;

        public static double[] UpperStamp(double height)
        {
            return new[] { UpperStampLeft, height - UpperStampTopMargin - UpperStampHeight,
                UpperStampLeft + UpperStampWidth, height - UpperStampTopMargin };
        }

        public static double BottomLimit(double width, double right)
        {
            return right <= width - TitleBlockWidth - TitleBlockGap ? FrameBottom : TitleBlockTop;
        }

        public static bool InsideFrame(double[] bounds, double width, double height)
        {
            return bounds[0] >= 0.023 && bounds[2] <= width - 0.007
                && bounds[1] >= BottomLimit(width, bounds[2]) && bounds[3] <= height - 0.007
                && !NativeLayout.Overlap(bounds, UpperStamp(height), 0);
        }

        public static bool StrokeInsideFrame(double[] line, double width, double height)
        {
            return InsideFrame(new[] { line[0], line[1], line[0], line[1] }, width, height)
                && InsideFrame(new[] { line[2], line[3], line[2], line[3] }, width, height)
                && !NativeLayout.SegmentHits(line, new[] { width - TitleBlockWidth - TitleBlockGap, 0, width, TitleBlockTop })
                && !NativeLayout.SegmentHits(line, UpperStamp(height));
        }

        public static double[] FitViewCenter(double x, double y, double[] bounds, double width, double height)
        {
            double halfWidth = (bounds[2] - bounds[0]) / 2, halfHeight = (bounds[3] - bounds[1]) / 2;
            const double Left = 0.025, Edge = 0.009;
            double fittedX = Math.Max(Left + halfWidth, Math.Min(x, width - Edge - halfWidth));
            double bottom = BottomLimit(width, fittedX + halfWidth) + 0.002;
            if (halfWidth * 2 > width - Left - Edge || halfHeight * 2 > height - bottom - Edge)
            {
                throw new SheetCapacityException("The actual native view outline exceeds the usable sheet area.");
            }
            return new[] { fittedX, Math.Max(bottom + halfHeight, Math.Min(y, height - Edge - halfHeight)) };
        }

        public static double[] FindFreeBlock(double width, double height, double blockWidth, double blockHeight, IEnumerable<double[]> occupied, double gap)
        {
            var obstacles = occupied.ToArray();
            for (double y = FrameBottom; y + blockHeight < height - 0.007; y += BlockSearchStep)
            {
                for (double x = 0.026; x + blockWidth < width - 0.007; x += BlockSearchStep)
                {
                    var box = new[] { x, y, x + blockWidth, y + blockHeight };
                    if (InsideFrame(box, width, height) && !obstacles.Any(obstacle => NativeLayout.Overlap(box, obstacle, gap)))
                    {
                        return box;
                    }
                }
            }
            return null;
        }
        public static readonly SheetSpec[] Formats =
        {
            new SheetSpec
            {
                Name = "A4",
                Template = "A4.portrait.drwdot",
                Width = 0.210,
                Height = 0.297
            },
            new SheetSpec
            {
                Name = "A3",
                Template = "A3.landscape.drwdot",
                Width = 0.420,
                Height = 0.297
            },
            new SheetSpec
            {
                Name = "A2",
                Template = "A2.landscape.drwdot",
                Width = 0.594,
                Height = 0.420
            },
            new SheetSpec
            {
                Name = "A1",
                Template = "A1.landscape.drwdot",
                Width = 0.841,
                Height = 0.594
            }
        };
        public static IEnumerable<SheetSpec> Candidates(string requested)
        {
            return requested.Equals("auto", StringComparison.OrdinalIgnoreCase) ? Formats : Formats.Where(spec => spec.Name.Equals(requested, StringComparison.OrdinalIgnoreCase));
        }

        public static double MinimumMainScale(PartGeometry geometry)
        {
            return StandardScales.Last();
        }

        public static double NextSmallerScale(double current)
        {
            return StandardScales.FirstOrDefault(value => value < current - Geometry.ToleranceMetres);
        }

        public static double PreferredMainScale(PartGeometry geometry)
        {
            if (geometry.Family == "weldment")
            {
                return 0.2;
            }
            double length = geometry.Extent(geometry.Axis);
            if (geometry.Family == "shaft")
            {
                return length <= 0.350 ? 1 : 0.5;
            }

            if (geometry.Family == "plate")
            {
                return Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) <= 0.500 ? 1 : 0.5;
            }

            if (geometry.Family == "solid")
            {
                return 0.5;
            }

            if (geometry.Family == "disk" || geometry.Family == "gear")
            {
                return Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) > 0.150 ? 0.5 : 1;
            }

            if (geometry.Family == "assembly")
            {
                return Enumerable.Range(0, 3).Max(axis => geometry.Extent(axis)) <= 0.180 ? 1 : 0.25;
            }

            return 1;
        }
    }
}
