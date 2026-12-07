using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class DimensionRow
    {
        public string Name;
        public int Tangent, Side, Group;
        public bool Diameter;
        public double Low, High, Normal, GroupCentre;
        public double Midpoint { get { return (Low + High) / 2; } }
        public double Length { get { return High - Low; } }
    }

    public static class DimensionRows
    {
        public const double MinimumGap = 0.006;
        public const double Pitch = 0.008;
        private const double CentreTolerance = 0.002;
        private const double CoordinateTolerance = 0.00001;

        public static IEnumerable<double[]> NormalPositions(double[] original, int tangent, double step, int rings)
        {
            for (int ring = 1; ring <= rings; ring++)
            {
                foreach (int side in new[] { -1, 1 })
                {
                    var at = new[] { original[0], original[1] };
                    at[1 - tangent] += side * ring * step;
                    yield return at;
                }
            }
        }

        public static IEnumerable<double[]> WitnessLines(IEnumerable<double[]> lines, int tangent)
        {
            int normal = 1 - tangent;
            return lines.Where(line => Math.Abs(line[tangent + 2] - line[tangent]) < CoordinateTolerance
                && Math.Abs(line[normal + 2] - line[normal]) > CoordinateTolerance);
        }

        public static void Plan(IList<DimensionRow> rows, double[] bounds)
        {
            int groupNumber = 0;
            foreach (int tangent in new[] { 0, 1 })
            {
                var pending = rows.Where(row => row.Tangent == tangent).OrderByDescending(row => row.Length).ToList();
                while (pending.Count > 0)
                {
                    var outer = pending[0];
                    int normal = 1 - tangent;
                    double centre = (bounds[normal] + bounds[normal + 2]) / 2;
                    var members = pending.Where(row => (Math.Abs(row.Midpoint - outer.Midpoint) <= CentreTolerance
                        || Math.Abs(row.Low - outer.Low) <= CoordinateTolerance || Math.Abs(row.High - outer.High) <= CoordinateTolerance)
                        && row.Low >= outer.Low - CoordinateTolerance && row.High <= outer.High + CoordinateTolerance).OrderBy(row => row.Length).ToArray();
                    if (members.Any(row => row.Diameter))
                    {
                        // Offset thicknesses can share an end with the overall
                        // envelope without belonging to its coaxial diameter stack.
                        members = members.Where(row => Math.Abs(row.Midpoint - outer.Midpoint) <= CentreTolerance).ToArray();
                    }
                    else
                    {
                        // Separate ordinary feature dimensions placed on opposite sides of a profile.
                        members = members.Where(row => (row.Normal < centre) == (outer.Normal < centre)).ToArray();
                    }
                    foreach (var member in members)
                    {
                        pending.Remove(member);
                    }
                    if (members.Length < 2)
                    {
                        continue;
                    }
                    int side = members.Count(row => row.Normal < centre) * 2 >= members.Length ? -1 : 1;
                    bool ordered = members.All(row => Math.Sign(row.Normal - centre) == side)
                        && Enumerable.Range(1, members.Length - 1).All(index => Math.Abs(members[index].Normal - centre) > Math.Abs(members[index - 1].Normal - centre));
                    double edge = bounds[normal + (side < 0 ? 0 : 2)];
                    double nearest = side < 0 ? Math.Max(members.Where(row => row.Normal < centre).Max(row => row.Normal), edge - MinimumGap)
                        : Math.Min(members.Where(row => row.Normal >= centre).Min(row => row.Normal), edge + MinimumGap);
                    for (int index = 0; index < members.Length; index++)
                    {
                        members[index].Group = groupNumber + 1;
                        members[index].Side = side;
                        members[index].GroupCentre = centre;
                        if (!ordered)
                        {
                            members[index].Normal = nearest + side * index * Pitch;
                        }
                    }
                    groupNumber++;
                }
            }
        }

        public static bool CorrectOrder(double firstLength, double firstDistance, double secondLength, double secondDistance, double gap)
        {
            if (Math.Abs(firstLength - secondLength) <= CoordinateTolerance)
            {
                return true;
            }
            return firstLength < secondLength ? firstDistance + gap <= secondDistance : secondDistance + gap <= firstDistance;
        }
    }
}
