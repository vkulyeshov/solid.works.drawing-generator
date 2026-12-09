using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class LeaderTriangle
    {
        public string Body;
        public double[][] Points;
    }

    public sealed class LeaderFacet
    {
        public string Body;
        public double[][] Model, Paper;
        public double[] Bounds;
    }

    public sealed class BodyLeaderTarget
    {
        public string Body;
        public double[] Model, Paper;
        public double Clearance, Score;
    }

    // Graphics facets locate visible annotation targets only. They never supply manufacturing dimensions.
    public static class BodyLeaderPlanner
    {
        private const double AreaTolerance = 1e-14;
        private const double DepthTolerance = 1e-7;
        private const int GridSteps = 10;
        private const int RadialSamples = 12;
        private const int SpatialCells = 24;
        private const double CentrePreferenceMetres = 0.0005;
        private const double CentreDistancePenalty = 4;
        private const double AreaPreferenceMetres = 0.00005;
        private const double SquareMetresToSquareMillimetres = 1000000;
        private static readonly double[] ProbeRadii = { 0.0001, 0.0002, 0.0003, 0.0005, 0.0008, 0.0012, 0.002, 0.003, 0.004 };

        private sealed class Scene : List<LeaderFacet>
        {
            private readonly Dictionary<int, List<LeaderFacet>> cells = new Dictionary<int, List<LeaderFacet>>();
            private double left, bottom, width, height;
            private int Cell(double value, double low, double extent)
            {
                return Math.Max(0, Math.Min(SpatialCells - 1, (int)((value - low) / extent * SpatialCells)));
            }
            public void Index()
            {
                if (Count == 0)
                {
                    return;
                }
                left = this.Min(face => face.Bounds[0]);
                bottom = this.Min(face => face.Bounds[1]);
                width = Math.Max(DepthTolerance, this.Max(face => face.Bounds[2]) - left);
                height = Math.Max(DepthTolerance, this.Max(face => face.Bounds[3]) - bottom);
                foreach (var face in this)
                {
                    for (int x = Cell(face.Bounds[0], left, width); x <= Cell(face.Bounds[2], left, width); x++)
                    {
                        for (int y = Cell(face.Bounds[1], bottom, height); y <= Cell(face.Bounds[3], bottom, height); y++)
                        {
                            int key = x + y * SpatialCells;
                            if (!cells.ContainsKey(key))
                            {
                                cells[key] = new List<LeaderFacet>();
                            }
                            cells[key].Add(face);
                        }
                    }
                }
            }
            public IEnumerable<LeaderFacet> At(double x, double y)
            {
                int key = Cell(x, left, width) + Cell(y, bottom, height) * SpatialCells;
                return cells.ContainsKey(key) ? cells[key] : Enumerable.Empty<LeaderFacet>();
            }
        }

        private static List<double[]> Clip(List<double[]> polygon, int axis, double limit, bool below)
        {
            var result = new List<double[]>();
            for (int index = 0; index < polygon.Count; index++)
            {
                var a = polygon[index];
                var b = polygon[(index + 1) % polygon.Count];
                bool insideA = below ? a[axis] <= limit : a[axis] >= limit;
                bool insideB = below ? b[axis] <= limit : b[axis] >= limit;
                if (insideA)
                {
                    result.Add(a);
                }
                if (insideA != insideB)
                {
                    double fraction = (limit - a[axis]) / (b[axis] - a[axis]);
                    result.Add(a.Zip(b, (first, last) => first + fraction * (last - first)).ToArray());
                }
            }
            return result;
        }

        public static List<LeaderFacet> Project(IEnumerable<LeaderTriangle> triangles, Func<double[], double[]> project,
            int breakAxis = 0, IEnumerable<double[]> omittedRanges = null)
        {
            var result = new Scene();
            foreach (var triangle in triangles)
            {
                var polygons = new List<List<double[]>> { triangle.Points.ToList() };
                foreach (var range in omittedRanges ?? Enumerable.Empty<double[]>())
                {
                    polygons = polygons.SelectMany(polygon => new[] { Clip(polygon, breakAxis, range[0], true), Clip(polygon, breakAxis, range[1], false) })
                        .Where(polygon => polygon.Count >= 3).ToList();
                }
                foreach (var polygon in polygons)
                {
                    for (int index = 1; index < polygon.Count - 1; index++)
                    {
                        var points = new[] { polygon[0], polygon[index], polygon[index + 1] };
                        var paper = points.Select(project).ToArray();
                        double area = (paper[1][0] - paper[0][0]) * (paper[2][1] - paper[0][1])
                            - (paper[2][0] - paper[0][0]) * (paper[1][1] - paper[0][1]);
                        if (Math.Abs(area) > AreaTolerance)
                        {
                            result.Add(new LeaderFacet { Body = triangle.Body, Model = points, Paper = paper,
                                Bounds = new[] { paper.Min(p => p[0]), paper.Min(p => p[1]), paper.Max(p => p[0]), paper.Max(p => p[1]) } });
                        }
                    }
                }
            }
            result.Index();
            return result;
        }

        private static double[] Weights(LeaderFacet face, double x, double y)
        {
            var a = face.Paper[0];
            var b = face.Paper[1];
            var c = face.Paper[2];
            double denominator = (b[1] - c[1]) * (a[0] - c[0]) + (c[0] - b[0]) * (a[1] - c[1]);
            double first = ((b[1] - c[1]) * (x - c[0]) + (c[0] - b[0]) * (y - c[1])) / denominator;
            double second = ((c[1] - a[1]) * (x - c[0]) + (a[0] - c[0]) * (y - c[1])) / denominator;
            return new[] { first, second, 1 - first - second };
        }

        public static BodyLeaderTarget VisibleAt(IList<LeaderFacet> faces, double x, double y)
        {
            BodyLeaderTarget nearest = null;
            var scene = faces as Scene;
            foreach (var face in scene == null ? (IEnumerable<LeaderFacet>)faces : scene.At(x, y))
            {
                if (x < face.Bounds[0] || x > face.Bounds[2] || y < face.Bounds[1] || y > face.Bounds[3])
                {
                    continue;
                }
                var weights = Weights(face, x, y);
                if (weights.Any(value => value < -AreaTolerance))
                {
                    continue;
                }
                double depth = Enumerable.Range(0, 3).Sum(index => weights[index] * face.Paper[index][2]);
                if (nearest == null || depth > nearest.Paper[2] + DepthTolerance)
                {
                    nearest = new BodyLeaderTarget { Body = face.Body, Paper = new[] { x, y, depth },
                        Model = Enumerable.Range(0, 3).Select(axis => Enumerable.Range(0, 3).Sum(index => weights[index] * face.Model[index][axis])).ToArray() };
                }
            }
            return nearest;
        }

        private static bool Touches(double[] a, double[] b)
        {
            return a[0] <= b[2] + DepthTolerance && b[0] <= a[2] + DepthTolerance
                && a[1] <= b[3] + DepthTolerance && b[1] <= a[3] + DepthTolerance;
        }

        public static BodyLeaderTarget Locate(IList<LeaderFacet> faces, IEnumerable<string> bodies)
        {
            var names = new HashSet<string>(bodies);
            BodyLeaderTarget best = null;
            foreach (var body in faces.Where(face => names.Contains(face.Body)).GroupBy(face => face.Body))
            {
                var remaining = body.ToList();
                while (remaining.Count > 0)
                {
                    var region = new List<LeaderFacet> { remaining[0] };
                    remaining.RemoveAt(0);
                    for (int at = 0; at < region.Count; at++)
                    {
                        var adjacent = remaining.Where(face => Touches(region[at].Bounds, face.Bounds)).ToArray();
                        region.AddRange(adjacent);
                        foreach (var face in adjacent)
                        {
                            remaining.Remove(face);
                        }
                    }
                    var bounds = new[] { region.Min(face => face.Bounds[0]), region.Min(face => face.Bounds[1]),
                        region.Max(face => face.Bounds[2]), region.Max(face => face.Bounds[3]) };
                    var center = new[] { (bounds[0] + bounds[2]) / 2, (bounds[1] + bounds[3]) / 2 };
                    var candidates = new List<double[]> { center };
                    candidates.AddRange(region.Select(face => new[] { face.Paper.Average(p => p[0]), face.Paper.Average(p => p[1]) }));
                    for (int x = 1; x < GridSteps; x++)
                    {
                        for (int y = 1; y < GridSteps; y++)
                        {
                            candidates.Add(new[] { bounds[0] + (bounds[2] - bounds[0]) * x / GridSteps,
                                bounds[1] + (bounds[3] - bounds[1]) * y / GridSteps });
                        }
                    }
                    foreach (var point in candidates)
                    {
                        var hit = VisibleAt(faces, point[0], point[1]);
                        if (hit == null || hit.Body != body.Key)
                        {
                            continue;
                        }
                        double clearance = 0;
                        foreach (double radius in ProbeRadii)
                        {
                            bool interior = Enumerable.Range(0, RadialSamples).All(index =>
                            {
                                double angle = index * 2 * Math.PI / RadialSamples;
                                var sample = VisibleAt(faces, point[0] + radius * Math.Cos(angle), point[1] + radius * Math.Sin(angle));
                                return sample != null && sample.Body == body.Key;
                            });
                            if (!interior)
                            {
                                break;
                            }
                            clearance = radius;
                        }
                        if (clearance == 0)
                        {
                            continue;
                        }
                        double distance = Math.Pow((point[0] - center[0]) / Math.Max(DepthTolerance, bounds[2] - bounds[0]), 2)
                            + Math.Pow((point[1] - center[1]) / Math.Max(DepthTolerance, bounds[3] - bounds[1]), 2);
                        hit.Clearance = clearance;
                        hit.Score = clearance + CentrePreferenceMetres / (1 + CentreDistancePenalty * distance)
                            + AreaPreferenceMetres * Math.Log(1 + (bounds[2] - bounds[0]) * (bounds[3] - bounds[1]) * SquareMetresToSquareMillimetres);
                        if (best == null || hit.Score > best.Score)
                        {
                            best = hit;
                        }
                    }
                }
            }
            return best;
        }
    }
}
