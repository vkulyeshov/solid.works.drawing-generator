using System;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class ExactBounds
    {
        private static readonly double[] Identity =
        {
            1,
            0,
            0,
            0,
            1,
            0,
            0,
            0,
            1,
            0,
            0,
            0,
            1,
            0,
            0,
            0
        };
        private sealed class Instance
        {
            public Body2 Body;
            public double[] Transform;
        }

        private static double[] Transform(double[] p, double[] m)
        {
            return new[]
            {
                (p[0] * m[0] + p[1] * m[3] + p[2] * m[6]) * m[12] + m[9],
                (p[0] * m[1] + p[1] * m[4] + p[2] * m[7]) * m[12] + m[10],
                (p[0] * m[2] + p[1] * m[5] + p[2] * m[8]) * m[12] + m[11]
            };
        }

        public static double[] Point(ModelDoc2 model, int axis, bool maximum)
        {
            var direction = new double[3];
            direction[axis] = 1;
            return Point(model, direction, maximum);
        }

        public static double[] Point(ModelDoc2 model, double[] direction, bool maximum, Body2[] selectedBodies = null)
        {
            var instances = new List<Instance>();
            if (model.GetType() == SwApi.PartDocument)
            {
                var bodies = selectedBodies == null ? ((PartDoc)model).GetBodies2(0, true) as object[] : Array.ConvertAll(selectedBodies, body => (object)body);
                if (bodies != null)
                {
                    foreach (Body2 body in bodies)
                    {
                        instances.Add(new Instance { Body = body, Transform = Identity });
                    }
                }
            }
            else
            {
                var components = ((AssemblyDoc)model).GetComponents(false) as object[];
                if (components != null)
                {
                    foreach (Component2 component in components)
                    {
                        if (component.IsSuppressed() || component.IsHidden(true))
                        {
                            continue;
                        }

                        object bodyInfo;
                        var bodies = component.GetBodies3(0, out bodyInfo) as object[];
                        if (bodies == null)
                        {
                            continue;
                        }

                        var transform = component.Transform2 as MathTransform;
                        var matrix = transform == null ? Identity : (double[])transform.ArrayData;
                        foreach (Body2 body in bodies)
                        {
                            instances.Add(new Instance { Body = body, Transform = matrix });
                        }
                    }
                }
            }

            double sign = maximum ? 1 : -1;
            double[] best = null;
            foreach (var instance in instances)
            {
                var matrix = instance.Transform;
                double x, y, z;
                if (!instance.Body.GetExtremePoint(sign * (direction[0] * matrix[0] + direction[1] * matrix[1] + direction[2] * matrix[2]),
                    sign * (direction[0] * matrix[3] + direction[1] * matrix[4] + direction[2] * matrix[5]),
                    sign * (direction[0] * matrix[6] + direction[1] * matrix[7] + direction[2] * matrix[8]), out x, out y, out z))
                {
                    throw new InvalidOperationException("Exact body extremum could not be calculated.");
                }

                var point = Transform(new[] { x, y, z }, matrix);
                if (best == null || (point[0] * direction[0] + point[1] * direction[1] + point[2] * direction[2]) * sign
                    > (best[0] * direction[0] + best[1] * direction[1] + best[2] * direction[2]) * sign)
                {
                    best = point;
                }
            }

            if (best == null)
            {
                throw new InvalidOperationException("No visible body is available for an exact overall dimension.");
            }

            return best;
        }
    }
}
