using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class VirtualCorner
    {
        public double[] Point, FirstFoot, SecondFoot;
        public bool Chamfer;
        public double Size;
    }

    public sealed class ProfileSpan
    {
        public double[] A, B;
        public int Axis, Count = 1;
        public bool MaximumArcs;
        public bool Internal;
        public double ArcExtra;
        public double AvailableRun;
        public string Role;
    }

    public static class ProfilePlanner
    {
        private const double MinimumSpanMetres = 0.002;
        public static double[] Project(double[] p, double[] m)
        {
            return new[]
            {
                p[0] * m[0] + p[1] * m[3] + p[2] * m[6],
                p[0] * m[1] + p[1] * m[4] + p[2] * m[7]
            };
        }

        public static bool Slot(BoundaryGeometry boundary)
        {
            return !boundary.Outer && boundary.Edges.Count == 4 && boundary.Edges.Count(edge => edge.Kind == "line") == 2 && boundary.Edges.Count(edge => edge.Kind == "circle" && !edge.FullCircle) == 2 && boundary.Edges.Where(edge => edge.Kind == "circle").Select(edge => Geometry.Key(edge.Radius)).Distinct().Count() == 1;
        }

        private static bool RoundedRectangle(BoundaryGeometry boundary)
        {
            return boundary.Outer && boundary.Edges.Count == 8 && boundary.Edges.Count(edge => edge.Kind == "line") == 4 && boundary.Edges.Count(edge => edge.Kind == "circle") == 4;
        }

        private static List<double[]> Points(BoundaryGeometry boundary)
        {
            return boundary.Edges.SelectMany(edge => new[] { edge.A, edge.B }).Where(point => point != null).ToList();
        }

        private static bool Symmetric(BoundaryGeometry boundary, double[] matrix, int axis, double center)
        {
            var points = Points(boundary).Select(point => Project(point, matrix)).ToArray();
            return points.Length > 0 && points.All(point => points.Any(other => Math.Abs(other[axis] + point[axis] - 2 * center) < Geometry.ToleranceMetres && Math.Abs(other[1 - axis] - point[1 - axis]) < Geometry.ToleranceMetres));
        }

        public static IEnumerable<double[]> SymmetryAxes(PartGeometry geometry, double[] matrix)
        {
            var edges = geometry.Boundaries.SelectMany(loop => loop.Edges).ToArray();
            var points = edges.SelectMany(edge => new[] { edge.A, edge.B, edge.Center }).Where(point => point != null).Select(point => Project(point, matrix)).ToArray();
            if (points.Length == 0)
            {
                yield break;
            }
            for (int axis = 0; axis < 2; axis++)
            {
                double center = (points.Min(point => point[axis]) + points.Max(point => point[axis])) / 2;
                Func<double[], double[], bool> mirror = (first, second) =>
                {
                    if (first == null || second == null)
                    {
                        return first == null && second == null;
                    }
                    var a = Project(first, matrix);
                    var b = Project(second, matrix);
                    return Math.Abs(a[axis] + b[axis] - 2 * center) < Geometry.ToleranceMetres && Math.Abs(a[1 - axis] - b[1 - axis]) < Geometry.ToleranceMetres;
                };
                if (edges.All(edge => edges.Any(other => edge.Kind == other.Kind && Math.Abs(edge.Radius - other.Radius) < Geometry.ToleranceMetres
                    && mirror(edge.Center, other.Center)
                    && ((mirror(edge.A, other.A) && mirror(edge.B, other.B)) || (mirror(edge.A, other.B) && mirror(edge.B, other.A))))))
                {
                    yield return new[] { (double)axis, center };
                }
            }
        }

        private static bool Close(double[] first, double[] second)
        {
            return first != null && second != null && Geometry.Distance(first, second) < Geometry.ToleranceMetres;
        }

        private static BoundaryGeometry Normalize(BoundaryGeometry boundary, double[] matrix, List<VirtualCorner> corners)
        {
            var lines = boundary.Edges.Where(edge => edge.Kind == "line" && edge.A != null && edge.B != null).Select(edge => new EdgeGeometry { Kind = "line", A = (double[])edge.A.Clone(), B = (double[])edge.B.Clone() }).ToList();
            var removed = new HashSet<EdgeGeometry>();
            foreach (var joining in boundary.Edges.Where(edge => edge.A != null && edge.B != null))
            {
                bool chamfer = joining.Kind == "line";
                if (chamfer)
                {
                    var a = Project(joining.A, matrix);
                    var b = Project(joining.B, matrix);
                    if (Math.Abs(a[0] - b[0]) < Geometry.ToleranceMetres || Math.Abs(a[1] - b[1]) < Geometry.ToleranceMetres || Math.Abs(Math.Abs(a[0] - b[0]) - Math.Abs(a[1] - b[1])) > Geometry.ToleranceMetres)
                    {
                        continue;
                    }
                }
                else if (joining.Kind != "circle" || joining.FullCircle)
                {
                    continue;
                }

                var previous = lines.FirstOrDefault(line => !removed.Contains(line) && !(Close(line.A, joining.A) && Close(line.B, joining.B)) && !(Close(line.B, joining.A) && Close(line.A, joining.B)) && (Close(line.A, joining.A) || Close(line.B, joining.A)));
                var next = lines.FirstOrDefault(line => line != previous && !removed.Contains(line) && !(Close(line.A, joining.A) && Close(line.B, joining.B)) && !(Close(line.B, joining.A) && Close(line.A, joining.B)) && (Close(line.A, joining.B) || Close(line.B, joining.B)));
                if (previous == null || next == null)
                {
                    continue;
                }

                var p = Project(previous.A, matrix);
                var q = Project(previous.B, matrix);
                var r = Project(next.A, matrix);
                var s = Project(next.B, matrix);
                double dx = q[0] - p[0], dy = q[1] - p[1], ex = s[0] - r[0], ey = s[1] - r[1];
                double cross = dx * ey - dy * ex;
                if (Math.Abs(cross) < Geometry.ToleranceMetres * Geometry.ToleranceMetres)
                {
                    continue;
                }

                if (chamfer && Math.Abs(dx * ex + dy * ey) > 0.000001 * Math.Sqrt((dx * dx + dy * dy) * (ex * ex + ey * ey)))
                {
                    continue;
                }

                double along = ((r[0] - p[0]) * ey - (r[1] - p[1]) * ex) / cross;
                var point = Enumerable.Range(0, 3).Select(axis => previous.A[axis] + along * (previous.B[axis] - previous.A[axis])).ToArray();
                corners.Add(new VirtualCorner { Point = point, FirstFoot = joining.A, SecondFoot = joining.B, Chamfer = chamfer, Size = chamfer ? Math.Abs(Project(joining.A, matrix)[0] - Project(joining.B, matrix)[0]) : joining.Radius });
                if (Close(previous.A, joining.A))
                {
                    previous.A = point;
                }
                else
                {
                    previous.B = point;
                }

                if (Close(next.A, joining.B))
                {
                    next.A = point;
                }
                else
                {
                    next.B = point;
                }

                if (chamfer)
                {
                    var bevel = lines.FirstOrDefault(line => (Close(line.A, joining.A) && Close(line.B, joining.B)) || (Close(line.B, joining.A) && Close(line.A, joining.B)));
                    if (bevel != null)
                    {
                        removed.Add(bevel);
                    }
                }
            }

            return new BoundaryGeometry
            {
                Outer = boundary.Outer,
                Edges = lines.Where(line => !removed.Contains(line)).ToList()
            };
        }

        public static List<VirtualCorner> Corners(PartGeometry geometry, double[] matrix)
        {
            var result = new List<VirtualCorner>();
            foreach (var boundary in geometry.Boundaries.Where(loop => !Slot(loop)))
            {
                Normalize(boundary, matrix, result);
            }

            return result;
        }

        public static List<EdgeGeometry> InclinedEdges(PartGeometry geometry, double[] matrix)
        {
            return geometry.Boundaries.Where(loop => !Slot(loop)).Select(loop => Normalize(loop, matrix, new List<VirtualCorner>())).SelectMany(loop => loop.Edges).Where(edge =>
            {
                var a = Project(edge.A, matrix);
                var b = Project(edge.B, matrix);
                return Math.Abs(a[0] - b[0]) > Geometry.ToleranceMetres && Math.Abs(a[1] - b[1]) > Geometry.ToleranceMetres;
            }).ToList();
        }

        public static IEnumerable<ProfileSpan> OpposedFlats(BoundaryGeometry loop, double[] matrix)
        {
            var lines = loop.Edges.Where(edge => edge.Kind == "line").ToArray();
            var seen = new HashSet<string>();
            foreach (var first in lines)
            {
                var a = Project(first.A, matrix);
                var b = Project(first.B, matrix);
                double dx = b[0] - a[0], dy = b[1] - a[1];
                double length = Math.Sqrt(dx * dx + dy * dy);
                if (length < Geometry.ToleranceMetres)
                {
                    continue;
                }
                int axis = Math.Abs(dx) / length > Geometry.AxisCosine ? 1 : Math.Abs(dy) / length > Geometry.AxisCosine ? 0 : -1;
                if (axis < 0 || seen.Contains(axis.ToString()))
                {
                    continue;
                }
                var opposite = lines.Where(edge => edge != first).FirstOrDefault(edge =>
                {
                    var c = Project(edge.A, matrix);
                    var d = Project(edge.B, matrix);
                    return Math.Abs(c[axis] - d[axis]) < Geometry.ToleranceMetres
                        && Math.Abs(c[axis] - a[axis]) > Geometry.ToleranceMetres
                        && Math.Min(Math.Max(a[1 - axis], b[1 - axis]), Math.Max(c[1 - axis], d[1 - axis]))
                           > Math.Max(Math.Min(a[1 - axis], b[1 - axis]), Math.Min(c[1 - axis], d[1 - axis])) + Geometry.ToleranceMetres;
                });
                if (opposite == null)
                {
                    continue;
                }
                seen.Add(axis.ToString());
                yield return new ProfileSpan
                {
                    A = first.A.Zip(first.B, (x, y) => (x + y) / 2).ToArray(),
                    B = opposite.A.Zip(opposite.B, (x, y) => (x + y) / 2).ToArray(),
                    Axis = axis,
                    Role = "bore-across-flats"
                };
            }
        }

        public static ProfileSpan RegularPolygon(BoundaryGeometry loop, double[] matrix)
        {
            var lines = loop.Edges.Where(edge => edge.Kind == "line").ToArray();
            if (lines.Length < 5 || lines.Length > 12)
            {
                return null;
            }

            var points = Points(loop);
            var projected = points.Select(point => Project(point, matrix)).ToArray();
            var center = new[]
            {
                (projected.Min(p => p[0]) + projected.Max(p => p[0])) / 2,
                (projected.Min(p => p[1]) + projected.Max(p => p[1])) / 2
            };
            var faces = lines.Select(edge =>
            {
                var a = Project(edge.A, matrix);
                var b = Project(edge.B, matrix);
                double dx = b[0] - a[0], dy = b[1] - a[1], length = Math.Sqrt(dx * dx + dy * dy);
                var normal = new[]
                {
                    -dy / length,
                    dx / length
                };
                double distance = normal[0] * (a[0] - center[0]) + normal[1] * (a[1] - center[1]);
                if (distance < 0)
                {
                    normal[0] *= -1;
                    normal[1] *= -1;
                    distance = -distance;
                }

                return new
                {
                    Edge = edge,
                    Normal = normal,
                    Distance = distance
                };
            }).ToArray();
            if (faces.Any(face => Math.Abs(face.Distance - faces[0].Distance) > Geometry.ToleranceMetres))
            {
                return null;
            }

            var chosen = faces.OrderByDescending(face => Math.Max(Math.Abs(face.Normal[0]), Math.Abs(face.Normal[1]))).First();
            var opposite = faces.FirstOrDefault(face => face.Normal[0] * chosen.Normal[0] + face.Normal[1] * chosen.Normal[1] < -Geometry.AxisCosine);
            if (opposite == null)
            {
                return null;
            }

            int axis = Math.Abs(chosen.Normal[0]) > Geometry.AxisCosine ? 0 : Math.Abs(chosen.Normal[1]) > Geometry.AxisCosine ? 1 : -1;
            return new ProfileSpan
            {
                A = Enumerable.Range(0, 3).Select(i => (chosen.Edge.A[i] + chosen.Edge.B[i]) / 2).ToArray(),
                B = Enumerable.Range(0, 3).Select(i => (opposite.Edge.A[i] + opposite.Edge.B[i]) / 2).ToArray(),
                Axis = axis,
                Role = "polygon-across-flats"
            };
        }

        public static List<ProfileSpan> Build(PartGeometry geometry, double[] matrix)
        {
            var spans = new List<ProfileSpan>();
            var slots = geometry.Boundaries.Where(Slot).ToArray();
            foreach (var group in slots.GroupBy(loop =>
            {
                var arcs = loop.Edges.Where(edge => edge.Kind == "circle").ToArray();
                return Geometry.Key(arcs[0].Radius) + "|" + Geometry.Key(Geometry.Distance(arcs[0].Center, arcs[1].Center));
            }))
            {
                var sample = group.First();
                var arcs = sample.Edges.Where(edge => edge.Kind == "circle").ToArray();
                var a = Project(arcs[0].Center, matrix);
                var b = Project(arcs[1].Center, matrix);
                int along = Math.Abs(a[0] - b[0]) > Math.Abs(a[1] - b[1]) ? 0 : 1;
                var lines = sample.Edges.Where(edge => edge.Kind == "line").ToArray();
                var first = Enumerable.Range(0, 3).Select(axis => (lines[0].A[axis] + lines[0].B[axis]) / 2).ToArray();
                var second = Enumerable.Range(0, 3).Select(axis => (lines[1].A[axis] + lines[1].B[axis]) / 2).ToArray();
                spans.Add(new ProfileSpan { A = first, B = second, Axis = 1 - along, Count = group.Count(), Role = "slot-width", Internal = true, AvailableRun = Geometry.Distance(arcs[0].Center, arcs[1].Center) });
                spans.Add(new ProfileSpan { A = arcs[0].Center, B = arcs[1].Center, Axis = along, Count = group.Count(), MaximumArcs = true, ArcExtra = arcs[0].Radius * 2, Role = "slot-length" });
                if (group.Count() > 1)
                {
                    var centers = group.Select(loop => Enumerable.Range(0, 3).Select(axis => loop.Edges.Where(edge => edge.Kind == "circle").Average(edge => edge.Center[axis])).ToArray()).ToArray();
                    int patternAxis = Enumerable.Range(0, 2).OrderByDescending(axis => centers.Max(point => Project(point, matrix)[axis]) - centers.Min(point => Project(point, matrix)[axis])).First();
                    var ordered = centers.OrderBy(point => Project(point, matrix)[patternAxis]).ToArray();
                    spans.Add(new ProfileSpan { A = ordered.First(), B = ordered.Last(), Axis = patternAxis, Role = "slot-pitch" });
                }
            }

            foreach (var rawGroup in geometry.Boundaries.Where(loop => !Slot(loop) && !RoundedRectangle(loop)).GroupBy(loop => ShapeKey(loop, matrix)))
            {
                var raw = rawGroup.First();
                int repeated = rawGroup.Count();
                var boundary = Normalize(raw, matrix, new List<VirtualCorner>());
                var points = Points(boundary);
                if (points.Count == 0)
                {
                    continue;
                }

                var projected = points.Select(point => Project(point, matrix)).ToArray();
                var center = new[]
                {
                    (projected.Max(p => p[0]) + projected.Min(p => p[0])) / 2,
                    (projected.Max(p => p[1]) + projected.Min(p => p[1])) / 2
                };
                for (int axis = 0; axis < 2; axis++)
                {
                    bool symmetric = Symmetric(boundary, matrix, axis, center[axis]);
                    if (!boundary.Outer && symmetric)
                    {
                        var supports = boundary.Edges.Where(edge => edge.Kind == "line" && Math.Abs(Project(edge.A, matrix)[axis] - Project(edge.B, matrix)[axis]) < Geometry.ToleranceMetres).SelectMany(edge => new[] { edge.A, edge.B }).GroupBy(point => Geometry.Key(Project(point, matrix)[axis])).Select(group => axis == 0 ? group.OrderBy(point => Project(point, matrix)[1]).First() : group.OrderByDescending(point => Project(point, matrix)[0]).First()).ToArray();
                        foreach (var left in supports.Where(point => Project(point, matrix)[axis] < center[axis] - Geometry.ToleranceMetres))
                        {
                            var right = supports.FirstOrDefault(point => Math.Abs(Project(point, matrix)[axis] + Project(left, matrix)[axis] - 2 * center[axis]) < Geometry.ToleranceMetres);
                            if (right != null)
                            {
                                spans.Add(new ProfileSpan { A = left, B = right, Axis = axis, Count = repeated, Role = "symmetric-cutout-span" });
                            }
                        }
                    }
                    else
                    {
                        foreach (var edge in boundary.Edges.Where(edge => edge.Kind == "line"))
                        {
                            var a = Project(edge.A, matrix);
                            var b = Project(edge.B, matrix);
                            if (Math.Abs(a[1 - axis] - b[1 - axis]) > Geometry.ToleranceMetres || Math.Abs(a[axis] - b[axis]) < MinimumSpanMetres)
                            {
                                continue;
                            }

                            if (symmetric && (a[axis] - center[axis]) * (b[axis] - center[axis]) > Geometry.ToleranceMetres * Geometry.ToleranceMetres)
                            {
                                continue;
                            }

                            if (boundary.Outer && axis == 1 && boundary.Edges.Any(other => other != edge && (Close(other.A, edge.A) || Close(other.B, edge.A) || Close(other.A, edge.B) || Close(other.B, edge.B)) && Math.Abs(Project(other.A, matrix)[0] - Project(other.B, matrix)[0]) > Geometry.ToleranceMetres && Math.Abs(Project(other.A, matrix)[1] - Project(other.B, matrix)[1]) > Geometry.ToleranceMetres))
                            {
                                continue;
                            }

                            spans.Add(new ProfileSpan { A = edge.A, B = edge.B, Axis = axis, Count = repeated, Role = "profile-element" });
                        }
                    }
                }
            }

            return spans.OrderBy(span => Math.Abs(Project(span.A, matrix)[span.Axis] - Project(span.B, matrix)[span.Axis]) + span.ArcExtra).ToList();
        }

        private static string ShapeKey(BoundaryGeometry loop, double[] matrix)
        {
            var points = Points(loop).Select(point => Project(point, matrix)).ToArray();
            if (points.Length == 0)
            {
                return Guid.NewGuid().ToString();
            }

            double x = (points.Min(p => p[0]) + points.Max(p => p[0])) / 2, y = (points.Min(p => p[1]) + points.Max(p => p[1])) / 2;
            var relative = points.Select(point => Geometry.Key(point[0] - x) + "," + Geometry.Key(point[1] - y)).Distinct().OrderBy(key => key);
            return loop.Outer + "|" + string.Join(";", relative) + "|" + string.Join(";", loop.Edges.Select(edge => edge.Kind + ":" + Geometry.Key(edge.Radius)).OrderBy(key => key));
        }
    }
}
