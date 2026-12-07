using System;

namespace SemanticDrawings
{
    public sealed class CentreLineEntity
    {
        public string View;
        public double[] Start, End;
    }

    public static class PresentationGeometry
    {
        private const double AxisExtension = 0.003;
        private const double DirectionTolerance = 1e-9;

        public static double[][] SlotAxes(double[] first, double[] last, double radius, double overrun)
        {
            double dx = last[0] - first[0], dy = last[1] - first[1];
            double length = Math.Sqrt(dx * dx + dy * dy);
            if (length < DirectionTolerance)
            {
                return new double[0][];
            }
            double x = dx / length, y = dy / length, extent = radius + overrun;
            return new[]
            {
                new[] { first[0] - x * extent, first[1] - y * extent, last[0] + x * extent, last[1] + y * extent },
                new[] { first[0] - y * extent, first[1] + x * extent, first[0] + y * extent, first[1] - x * extent },
                new[] { last[0] - y * extent, last[1] + x * extent, last[0] + y * extent, last[1] - x * extent }
            };
        }

        public static double[] AxisLine(double[] bounds, double[] origin, double[] direction)
        {
            double length = Math.Sqrt(direction[0] * direction[0] + direction[1] * direction[1]);
            if (length < DirectionTolerance)
            {
                return null;
            }

            double low = double.NegativeInfinity, high = double.PositiveInfinity;
            for (int axis = 0; axis < 2; axis++)
            {
                double component = direction[axis] / length;
                if (Math.Abs(component) < DirectionTolerance)
                {
                    if (origin[axis] < bounds[axis] || origin[axis] > bounds[axis + 2])
                    {
                        return null;
                    }

                    continue;
                }

                double first = (bounds[axis] - origin[axis]) / component;
                double last = (bounds[axis + 2] - origin[axis]) / component;
                low = Math.Max(low, Math.Min(first, last));
                high = Math.Min(high, Math.Max(first, last));
            }

            if (low > high)
            {
                return null;
            }

            return new[] { origin[0] + (low - AxisExtension) * direction[0] / length, origin[1] + (low - AxisExtension) * direction[1] / length, origin[0] + (high + AxisExtension) * direction[0] / length, origin[1] + (high + AxisExtension) * direction[1] / length };
        }
    }
}
