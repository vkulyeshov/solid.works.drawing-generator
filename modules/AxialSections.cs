using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class FlatSection
    {
        public double Station, Length, Width;
        public double[] A, B;
        public int Faces;
    }

    public static class AxialSections
    {
        private const double MinimumFeatureLength = 0.003;
        public static List<FlatSection> Build(PartGeometry geometry)
        {
            var faces = geometry.Planes.Where(plane => Math.Abs(plane.Normal[geometry.Axis]) < 1 - Geometry.AxisCosine && plane.Edges.Any()).Select(plane => new { Plane = plane, Points = plane.Edges.SelectMany(edge => new[] { edge.A, edge.B }).Where(point => point != null).ToArray() }).Where(item => item.Points.Length > 1).Select(item => new { item.Plane, Low = item.Points.Min(point => point[geometry.Axis]), High = item.Points.Max(point => point[geometry.Axis]) }).Where(item => item.High - item.Low >= MinimumFeatureLength);
            var result = new List<FlatSection>();
            foreach (var group in faces.GroupBy(item => Geometry.Key(item.Low) + "|" + Geometry.Key(item.High)))
            {
                var candidates = group.ToArray();
                foreach (var first in candidates.OrderByDescending(item => item.Plane.Normal.Max(value => Math.Abs(value))))
                {
                    int axis = Geometry.Dominant(first.Plane.Normal);
                    if (Math.Abs(first.Plane.Normal[axis]) < Geometry.AxisCosine)
                    {
                        continue;
                    }

                    var second = candidates.FirstOrDefault(item => item != first && item.Plane.Normal.Zip(first.Plane.Normal, (x, y) => x * y).Sum() < -Geometry.AxisCosine);
                    if (second == null)
                    {
                        continue;
                    }

                    double station = (first.Low + first.High) / 2;
                    var a = (double[])geometry.AxisOrigin.Clone();
                    var b = (double[])geometry.AxisOrigin.Clone();
                    a[geometry.Axis] = b[geometry.Axis] = station;
                    // Axially aligned planes supply exact support coordinates.
                    a[axis] = first.Plane.Origin[axis];
                    b[axis] = second.Plane.Origin[axis];
                    double width = Math.Abs(a[axis] - b[axis]);
                    if (width < Geometry.ToleranceMetres)
                    {
                        continue;
                    }

                    result.Add(new FlatSection { Station = station, Length = first.High - first.Low, Width = width, A = a, B = b, Faces = candidates.Length });
                    break;
                }
            }

            return result.OrderByDescending(section => section.Length).Take(2).OrderBy(section => section.Station).ToList();
        }
    }
}
