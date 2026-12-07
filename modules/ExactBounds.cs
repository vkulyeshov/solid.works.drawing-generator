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
            var instances = new List<Instance>();
            if (model.GetType() == SwApi.PartDocument)
            {
                var bodies = ((PartDoc)model).GetBodies2(0, true) as object[];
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
                if (!instance.Body.GetExtremePoint(sign * matrix[axis], sign * matrix[3 + axis], sign * matrix[6 + axis], out x, out y, out z))
                {
                    throw new InvalidOperationException("Exact body extremum could not be calculated.");
                }

                var point = Transform(new[] { x, y, z }, matrix);
                if (best == null || point[axis] * sign > best[axis] * sign)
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
