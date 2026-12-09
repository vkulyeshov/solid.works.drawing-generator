using System;
using System.Linq;
using System.Text.RegularExpressions;

namespace SemanticDrawings
{
    public static class TubeProfilePlanning
    {
        private const double NominalToleranceMm = 0.01;

        public static bool MatchesStandardSection(string description, PartGeometry geometry, double[] along, double[] up)
        {
            var nominal = WeldmentData.RectangularProfile(description);
            if (nominal == null || !Regex.IsMatch(description ?? "", @"\bГОСТ\s+(?:Р\s+)?\d+[\d.]*\s*[-–]\s*\d+", RegexOptions.IgnoreCase)
                || nominal[2] <= 0 || nominal.Take(2).Any(value => value <= nominal[2] * 2))
            {
                return false;
            }
            // Both opposed walls must agree with the supplied stock designation.
            // Extra surface levels from a machined profile keep its explicit end view.
            var sizes = new double[2];
            var directions = new[] { BodyViewFrame.Unit(up), BodyViewFrame.Unit(BodyViewFrame.Cross(up, along)) };
            for (int axis = 0; axis < directions.Length; axis++)
            {
                var direction = directions[axis];
                var levels = geometry.Planes.Where(face => Math.Abs(BodyViewFrame.Dot(BodyViewFrame.Unit(face.Normal), direction)) > Geometry.AxisCosine)
                    .Select(face => BodyViewFrame.Dot(face.Origin, direction)).GroupBy(Geometry.Key).Select(group => group.Average()).OrderBy(value => value).ToArray();
                if (levels.Length != 4 || Math.Abs((levels[1] - levels[0]) * 1000 - nominal[2]) > NominalToleranceMm
                    || Math.Abs((levels[3] - levels[2]) * 1000 - nominal[2]) > NominalToleranceMm)
                {
                    return false;
                }
                sizes[axis] = (levels[3] - levels[0]) * 1000;
            }
            return sizes.OrderBy(value => value).Zip(nominal.Take(2).OrderBy(value => value),
                (actual, expected) => Math.Abs(actual - expected) <= NominalToleranceMm).All(value => value);
        }
    }
}
