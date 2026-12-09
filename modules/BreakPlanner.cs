using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class BreakPlan
    {
        public int Axis;
        public double Low, High;
        public List<double[]> Intervals = new List<double[]>();
        public List<RepeatedFeaturePlan> Repetitions = new List<RepeatedFeaturePlan>();
        public IEnumerable<double[]> Ranges
        {
            get { return Intervals.Count == 0 ? (IEnumerable<double[]>)new[] { new[] { Low, High } } : Intervals; }
        }
    }

    public sealed class RepeatedFeaturePlan
    {
        public int Count;
        public double Pitch, Low, High, Area;
        public double[] Anchor;
    }

    // Only constant-section intervals may be omitted. No filename-specific rules.
    public static class BreakPlanner
    {
        public const double PaperGap = 0.008;
        private const double FeatureMargin = 0.010;
        private const double MinimumOmittedLength = 0.080;
        private const double MinimumAspect = 3;

        public static BreakPlan Find(PartGeometry geometry, int axis, double requiredReduction, double gapInModel = 0, Action<string> log = null)
        {
            if (geometry.BreakFaces.Count > 0)
            {
                return FindFromFaces(geometry, axis, requiredReduction, gapInModel, log);
            }
            if (!geometry.BreakGeometryVerified || geometry.AssemblyThreads.Count > 0)
            {
                return null;
            }
            double low = geometry.Bounds[axis], high = geometry.Bounds[axis + 3];
            double across = Enumerable.Range(0, 3).Where(index => index != axis).Max(index => geometry.Extent(index));
            if (high - low < across * MinimumAspect || requiredReduction <= Geometry.ToleranceMetres)
            {
                return null;
            }
            var protectedRanges = new List<double[]>();
            Action<double, double> protect = (a, b) => protectedRanges.Add(new[]
            {
                Math.Max(low, Math.Min(a, b) - FeatureMargin),
                Math.Min(high, Math.Max(a, b) + FeatureMargin)
            });
            protect(low, low);
            protect(high, high);
            foreach (var plane in geometry.Planes)
            {
                // Missing face bounds cannot establish an empty interval safely.
                if (plane.FaceBounds == null)
                {
                    return null;
                }
                double a = plane.FaceBounds[axis], b = plane.FaceBounds[axis + 3];
                double normal = Math.Abs(plane.Normal[axis]);
                if (normal > Geometry.ToleranceMetres)
                {
                    // Inclined faces and transverse transitions must remain complete.
                    protect(a, b);
                }
                else
                {
                    protect(a, a);
                    protect(b, b);
                }
            }
            foreach (var cylinder in geometry.Cylinders)
            {
                if (cylinder.Direction == axis)
                {
                    protect(cylinder.Low, cylinder.Low);
                    protect(cylinder.High, cylinder.High);
                }
                else
                {
                    protect(cylinder.Origin[axis] - cylinder.Radius, cylinder.Origin[axis] + cylinder.Radius);
                }
            }
            foreach (var cone in geometry.Cones)
            {
                var points = cone.Edges.SelectMany(edge => new[] { edge.A, edge.B, edge.Center }).Where(point => point != null).ToArray();
                if (points.Length == 0)
                {
                    return null;
                }
                protect(points.Min(point => point[axis]), points.Max(point => point[axis]));
            }
            var edges = geometry.Edges.Concat(geometry.Boundaries.SelectMany(boundary => boundary.Edges))
                .Concat(geometry.AssemblyProfiles.SelectMany(profile => profile.Boundaries).SelectMany(boundary => boundary.Edges))
                .Concat(geometry.Cones.SelectMany(cone => cone.Edges));
            foreach (var edge in edges)
            {
                if (edge.Kind == "circle" && edge.Center != null)
                {
                    protect(edge.Center[axis] - edge.Radius, edge.Center[axis] + edge.Radius);
                }
                else if (edge.A != null && edge.B != null)
                {
                    double length = Geometry.Distance(edge.A, edge.B);
                    double along = Math.Abs(edge.B[axis] - edge.A[axis]);
                    if (along > Geometry.ToleranceMetres && Math.Abs(length - along) > Geometry.ToleranceMetres)
                    {
                        protect(edge.A[axis], edge.B[axis]);
                    }
                    else
                    {
                        protect(edge.A[axis], edge.A[axis]);
                        protect(edge.B[axis], edge.B[axis]);
                    }
                }
                else
                {
                    return null;
                }
            }
            if (geometry.Planes.Count == 0 && geometry.Cylinders.Count == 0)
            {
                return null;
            }
            var free = new List<double[]>();
            double cursor = low;
            foreach (var range in protectedRanges.Where(range => range[1] >= low && range[0] <= high).OrderBy(range => range[0]))
            {
                if (range[0] > cursor)
                {
                    free.Add(new[] { cursor, range[0] });
                }
                cursor = Math.Max(cursor, range[1]);
            }
            var best = free.OrderByDescending(range => range[1] - range[0])
                .FirstOrDefault(range => range[1] - range[0] >= Math.Max(MinimumOmittedLength, requiredReduction));
            if (best == null)
            {
                return null;
            }
            double omitted = Math.Max(MinimumOmittedLength, requiredReduction);
            double middle = (best[0] + best[1]) / 2;
            return new BreakPlan { Axis = axis, Low = middle - omitted / 2, High = middle + omitted / 2 };
        }

        private const int MinimumPatternCount = 3;
        private const double PatternTolerance = Geometry.ToleranceMetres * 4;

        private static BreakPlan FindFromFaces(PartGeometry geometry, int axis, double requiredReduction, double gapInModel, Action<string> log)
        {
            double low = geometry.Bounds[axis], high = geometry.Bounds[axis + 3];
            double across = Enumerable.Range(0, 3).Where(index => index != axis).Max(index => geometry.Extent(index));
            if (requiredReduction <= Geometry.ToleranceMetres || high - low < across * MinimumAspect || geometry.AssemblyThreads.Count > 0)
            {
                return null;
            }
            var repeatedInterior = new HashSet<BreakFaceGeometry>();
            var patterns = new List<RepeatedFeaturePlan>();
            foreach (var group in geometry.BreakFaces.Where(face => face.Kind != "other").GroupBy(face => face.TranslationKey(axis)))
            {
                var stations = group.GroupBy(face => Geometry.Key(face.Bounds[axis]))
                    .OrderBy(station => station.First().Bounds[axis]).ToArray();
                var faces = stations.Select(station => station.First()).ToArray();
                foreach (var run in PeriodicRuns(faces, axis))
                {
                    int start = run.First(), end = run.Last();
                    for (int item = 1; item < run.Length - 1; item++)
                    {
                        foreach (var face in stations[run[item]])
                        {
                            repeatedInterior.Add(face);
                        }
                    }
                    double truePitch = Math.Abs((faces[run[1]].PatternBounds ?? faces[run[1]].Bounds)[axis]
                        - (faces[start].PatternBounds ?? faces[start].Bounds)[axis]);
                    patterns.Add(new RepeatedFeaturePlan { Count = run.Length, Pitch = truePitch,
                        Low = faces[start].Bounds[axis], High = faces[end].Bounds[axis + 3], Area = faces[start].Area,
                        Anchor = Enumerable.Range(0, 3).Select(index => (faces[start].Bounds[index] + faces[start].Bounds[index + 3]) / 2).ToArray() });
                }
            }
            var protectedRanges = new List<double[]>();
            Action<double, double> protect = (a, b) => protectedRanges.Add(new[] { Math.Max(low, a - FeatureMargin), Math.Min(high, b + FeatureMargin) });
            protect(low, low);
            protect(high, high);
            foreach (var face in geometry.BreakFaces.Where(face => !repeatedInterior.Contains(face)))
            {
                double a = face.Bounds[axis], b = face.Bounds[axis + 3];
                if (Longitudinal(face, axis))
                {
                    protect(a, a);
                    protect(b, b);
                }
                else
                {
                    // Unknown, inclined and unique transverse faces remain visible.
                    protect(a, b);
                }
            }
            var free = new List<double[]>();
            double cursor = low;
            foreach (var range in protectedRanges.OrderBy(range => range[0]))
            {
                if (range[0] - cursor >= MinimumOmittedLength)
                {
                    free.Add(new[] { cursor, range[0] });
                }
                cursor = Math.Max(cursor, range[1]);
            }
            var selected = new List<double[]>();
            if (log != null)
            {
                log("BREAK CANDIDATES axis=" + axis + "; repeated faces=" + repeatedInterior.Count
                    + "; free mm=" + string.Join(";", free.Select(range => (range[0] * 1000).ToString("0.##", System.Globalization.CultureInfo.InvariantCulture)
                        + ":" + (range[1] * 1000).ToString("0.##", System.Globalization.CultureInfo.InvariantCulture))));
                if (free.Count == 0)
                {
                    foreach (double fraction in new[] { 0.25, 0.75 })
                    {
                        double probe = low + (high - low) * fraction;
                        foreach (var face in geometry.BreakFaces.Where(face => !repeatedInterior.Contains(face) && !Longitudinal(face, axis)
                            && face.Bounds[axis] - MinimumOmittedLength <= probe && face.Bounds[axis + 3] + MinimumOmittedLength >= probe).Take(8))
                        {
                            log("BREAK BLOCKED " + face.Kind + "; bounds=" + string.Join(",", face.Bounds)
                                + "; normal=" + (face.Normal == null ? "" : string.Join(",", face.Normal)) + "; shape=" + face.Shape);
                        }
                    }
                }
            }
            double omitted = 0;
            foreach (var range in free.OrderByDescending(range => range[1] - range[0]))
            {
                selected.Add(range);
                omitted += range[1] - range[0];
                if (omitted >= requiredReduction + (selected.Count - 1) * gapInModel)
                {
                    var plan = new BreakPlan { Axis = axis, Low = selected.Min(item => item[0]), High = selected.Max(item => item[1]),
                        Intervals = selected.OrderBy(item => item[0]).ToList() };
                    // One representative face describes each physical repetition run.
                    plan.Repetitions = patterns.Where(pattern => selected.Any(item => item[0] < pattern.High && item[1] > pattern.Low))
                        .OrderByDescending(pattern => pattern.Area).Aggregate(new List<RepeatedFeaturePlan>(), (list, pattern) =>
                        {
                            if (!list.Any(existing => Math.Abs(existing.Pitch - pattern.Pitch) <= PatternTolerance
                                && Math.Abs(existing.Low - pattern.Low) < pattern.Pitch && Math.Abs(existing.High - pattern.High) < pattern.Pitch))
                            {
                                list.Add(pattern);
                            }
                            return list;
                        });
                    return plan;
                }
            }
            return null;
        }

        private static bool Longitudinal(BreakFaceGeometry face, int axis)
        {
            return (face.Kind == "plane" && Math.Abs(face.Normal[axis]) <= Geometry.ToleranceMetres)
                || (face.Kind == "cylinder" && Math.Abs(face.Normal[axis]) >= Geometry.AxisCosine)
                || (face.SweepDirection != null && Math.Abs(face.SweepDirection[axis]) >= Geometry.AxisCosine);
        }

        private static List<int[]> PeriodicRuns(BreakFaceGeometry[] faces, int axis)
        {
            var positions = faces.Select(face => face.Bounds[axis]).ToArray();
            var pitches = positions.SelectMany((position, index) => positions.Skip(index + 1).Select(next => next - position))
                .Where(pitch => pitch > PatternTolerance).GroupBy(Geometry.Key).Select(group => group.First()).OrderBy(pitch => pitch);
            var best = new List<int[]>();
            int bestCoverage = 0;
            foreach (double pitch in pitches)
            {
                var runs = new List<int[]>();
                for (int start = 0; start < positions.Length; start++)
                {
                    if (Array.FindIndex(positions, value => Math.Abs(value - (positions[start] - pitch)) <= PatternTolerance) >= 0)
                    {
                        continue;
                    }
                    var run = new List<int> { start };
                    int current = start;
                    while (current >= 0)
                    {
                        int next = Array.FindIndex(positions, current + 1, value => Math.Abs(value - (positions[current] + pitch)) <= PatternTolerance);
                        if (next < 0)
                        {
                            break;
                        }
                        run.Add(next);
                        current = next;
                    }
                    if (run.Count >= MinimumPatternCount)
                    {
                        runs.Add(run.ToArray());
                    }
                }
                int coverage = runs.Sum(run => run.Length);
                if (coverage > bestCoverage)
                {
                    best = runs;
                    bestCoverage = coverage;
                }
            }
            return best;
        }
    }
}
