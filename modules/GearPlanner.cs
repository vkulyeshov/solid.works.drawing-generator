using System;
using System.Collections.Generic;
using System.Linq;

namespace SemanticDrawings
{
    public sealed class ToothBevel
    {
        public EdgeGeometry LowFace, LowTip, HighFace, HighTip;
        public double IncludedAngle;
        public double[] RadialDirection;
        public int Count;
    }

    public sealed class GearPlan
    {
        public CircularPattern Pockets;
        public double RootRadius;
        public ToothBevel Bevel;
    }

    public static class GearPlanner
    {
        private const double AngleTolerance = 0.0001;
        private sealed class BevelSide
        {
            public EdgeGeometry Face, Tip;
            public int Count;
        }

        public static void OrientSection(PartGeometry geometry, GearPlan plan, double[] matrix)
        {
            if (plan == null || plan.Bevel == null)
            {
                return;
            }
            var bevel = plan.Bevel;
            var candidates = geometry.Cones.SelectMany(cone => cone.Edges)
                .Where(edge => edge.Kind == "circle" && Math.Abs(edge.Radius - bevel.LowTip.Radius) < Geometry.ToleranceMetres
                    && Math.Abs(edge.Center[geometry.Axis] - bevel.LowTip.Center[geometry.Axis]) < Geometry.ToleranceMetres)
                .Select(edge => edge.A == null ? edge.B : edge.B == null ? edge.A : edge.A.Zip(edge.B, (a, b) => (a + b) / 2).ToArray())
                .Where(point => point != null)
                .Select(point => Enumerable.Range(0, 3).Select(axis => axis == geometry.Axis ? 0 : point[axis] - geometry.AxisOrigin[axis]).ToArray())
                .Where(direction => Geometry.Distance(direction, new double[3]) > Geometry.ToleranceMetres)
                .Select(direction =>
                {
                    double length = Geometry.Distance(direction, new double[3]);
                    return direction.Select(value => value / length).ToArray();
                })
                .OrderByDescending(direction => Math.Abs(direction[0] * matrix[1] + direction[1] * matrix[4] + direction[2] * matrix[7])).ToArray();
            if (candidates.Length > 0)
            {
                bevel.RadialDirection = candidates[0];
            }
        }

        private static bool Coaxial(EdgeGeometry edge, PartGeometry geometry)
        {
            return edge.Kind == "circle" && edge.Center != null && edge.Axis != null && Math.Abs(edge.Axis[geometry.Axis]) > Geometry.AxisCosine && Enumerable.Range(0, 3).Where(axis => axis != geometry.Axis).All(axis => Math.Abs(edge.Center[axis] - geometry.AxisOrigin[axis]) < Geometry.ToleranceMetres);
        }

        public static GearPlan Build(PartGeometry geometry)
        {
            var arcs = geometry.Boundaries.Where(loop => loop.Outer).SelectMany(loop => loop.Edges).Where(edge => edge.Kind == "circle");
            var pattern = CircularPatterns.Find(arcs.Select(edge => new CylinderGeometry { Direction = geometry.Axis, Origin = edge.Center, Radius = edge.Radius }), geometry.Axis, geometry.AxisOrigin);
            if (pattern == null || pattern.PitchRadius <= pattern.FeatureRadius)
            {
                return null;
            }

            var plan = new GearPlan { Pockets = pattern, RootRadius = pattern.PitchRadius - pattern.FeatureRadius };
            var samples = new List<BevelSide>();
            foreach (var cone in geometry.Cones)
            {
                if (Math.Abs(cone.Axis[geometry.Axis]) < Geometry.AxisCosine)
                {
                    continue;
                }

                var circles = cone.Edges.Where(edge => Coaxial(edge, geometry)).OrderBy(edge => edge.Radius).ToArray();
                if (circles.Length < 2)
                {
                    continue;
                }

                var face = circles.First();
                var tip = circles.Last();
                double radial = tip.Radius - face.Radius;
                double axial = Math.Abs(tip.Center[geometry.Axis] - face.Center[geometry.Axis]);
                if (face.Radius <= plan.RootRadius || radial < Geometry.ToleranceMetres || axial < Geometry.ToleranceMetres)
                {
                    continue;
                }

                double angleToFace = Math.Atan2(axial, radial);
                if (Math.Abs(angleToFace - (Math.PI / 2 - Math.Abs(cone.HalfAngle))) > AngleTolerance)
                {
                    continue;
                }

                samples.Add(new BevelSide { Face = face, Tip = tip });
            }

            var sides = samples.GroupBy(sample => string.Join("|", new[] { sample.Face.Radius, sample.Tip.Radius, sample.Face.Center[geometry.Axis], sample.Tip.Center[geometry.Axis] }.Select(Geometry.Key)))
                .Select(group => new BevelSide { Face = group.First().Face, Tip = group.First().Tip, Count = group.Count() }).Where(side => side.Count == pattern.Count).ToArray();
            foreach (var low in sides.Where(side => side.Face.Center[geometry.Axis] < side.Tip.Center[geometry.Axis]))
            {
                var high = sides.FirstOrDefault(side => side.Face.Center[geometry.Axis] > side.Tip.Center[geometry.Axis] && side.Tip.Center[geometry.Axis] > low.Tip.Center[geometry.Axis] && Math.Abs(side.Tip.Radius - low.Tip.Radius) < Geometry.ToleranceMetres);
                if (high == null)
                {
                    continue;
                }

                var sample = low.Tip.A == null ? low.Tip.B : low.Tip.B == null ? low.Tip.A : low.Tip.A.Zip(low.Tip.B, (a, b) => (a + b) / 2).ToArray();
                if (sample == null)
                {
                    continue;
                }

                var direction = Enumerable.Range(0, 3).Select(axis => axis == geometry.Axis ? 0 : sample[axis] - geometry.AxisOrigin[axis]).ToArray();
                double length = Math.Sqrt(direction.Sum(value => value * value));
                if (length < Geometry.ToleranceMetres)
                {
                    continue;
                }

                plan.Bevel = new ToothBevel
                {
                    LowFace = low.Face,
                    LowTip = low.Tip,
                    HighFace = high.Face,
                    HighTip = high.Tip,
                    Count = pattern.Count,
                    RadialDirection = direction.Select(value => value / length).ToArray(),
                    IncludedAngle = Math.Atan2(low.Tip.Center[geometry.Axis] - low.Face.Center[geometry.Axis], low.Tip.Radius - low.Face.Radius) + Math.Atan2(high.Face.Center[geometry.Axis] - high.Tip.Center[geometry.Axis], high.Tip.Radius - high.Face.Radius)
                };
                break;
            }

            return plan;
        }

        public static double[] Point(PartGeometry geometry, ToothBevel bevel, EdgeGeometry circle)
        {
            return Enumerable.Range(0, 3).Select(axis => axis == geometry.Axis ? circle.Center[axis] : geometry.AxisOrigin[axis] + bevel.RadialDirection[axis] * circle.Radius).ToArray();
        }
    }
}
