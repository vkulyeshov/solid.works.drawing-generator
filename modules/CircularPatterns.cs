using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class CircularPattern
    {
        public double[] Center;
        public double PitchRadius, FeatureRadius;
        public int Count;
    }

    public static class CircularPatterns
    {
        private const int MinimumMembers = 3;
        private const double AngularTolerance = 0.0001;
        public static CircularPattern Find(IEnumerable<CylinderGeometry> source, int axis, double[] origin)
        {
            int[] planeAxes = Enumerable.Range(0, 3).Where(index => index != axis).ToArray();
            foreach (var group in source.Where(cylinder => cylinder.Direction == axis).GroupBy(cylinder => Geometry.Key(cylinder.Radius)).OrderBy(group => group.First().Radius))
            {
                var centers = group.Select(cylinder => cylinder.Origin).GroupBy(point => string.Join("|", planeAxes.Select(index => Geometry.Key(point[index])))).Select(points => points.First()).ToArray();
                if (centers.Length < MinimumMembers)
                {
                    continue;
                }

                var center = Enumerable.Range(0, 3).Select(index => centers.Average(point => point[index])).ToArray();
                if (planeAxes.Any(index => Math.Abs(center[index] - origin[index]) > Geometry.ToleranceMetres))
                {
                    continue;
                }

                var radii = centers.Select(point => Math.Sqrt(planeAxes.Sum(index => Math.Pow(point[index] - center[index], 2)))).ToArray();
                if (radii.Min() < Geometry.ToleranceMetres || radii.Max() - radii.Min() > Geometry.ToleranceMetres)
                {
                    continue;
                }

                var angles = centers.Select(point => Math.Atan2(point[planeAxes[1]] - center[planeAxes[1]], point[planeAxes[0]] - center[planeAxes[0]])).OrderBy(angle => angle).ToArray();
                double step = 2 * Math.PI / centers.Length;
                if (Enumerable.Range(0, angles.Length).Any(index => Math.Abs((index == angles.Length - 1 ? angles[0] + 2 * Math.PI : angles[index + 1]) - angles[index] - step) > AngularTolerance))
                {
                    continue;
                }

                return new CircularPattern
                {
                    Center = center,
                    PitchRadius = radii.Average(),
                    FeatureRadius = group.First().Radius,
                    Count = centers.Length
                };
            }

            return null;
        }
    }
}
