using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class BodyViewFrame
    {
        private const double ParallelLimit = 0.95;
        public static double Dot(double[] a, double[] b) { return a.Zip(b, (x, y) => x * y).Sum(); }
        public static double[] Cross(double[] a, double[] b)
        {
            return new[] { a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0] };
        }
        public static double[] Unit(double[] vector)
        {
            double length = Math.Sqrt(Dot(vector, vector));
            if (length < Geometry.ToleranceMetres)
            {
                throw new InvalidOperationException("A body view direction is degenerate.");
            }
            return vector.Select(value => value / length).ToArray();
        }
        public static double[] Matrix(double[] right, double[] up)
        {
            right = Unit(right);
            up = Unit(up.Zip(right, (value, x) => value - Dot(up, right) * x).ToArray());
            var normal = Unit(Cross(right, up));
            return new[] { right[0], up[0], normal[0], right[1], up[1], normal[1], right[2], up[2], normal[2],
                0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0 };
        }
        public static void Directions(PartGeometry geometry, bool tube, out double[] along, out double[] up)
        {
            var longest = geometry.Edges.Where(edge => edge.Kind == "line" && edge.A != null && edge.B != null)
                .OrderByDescending(edge => Geometry.Distance(edge.A, edge.B)).FirstOrDefault();
            along = longest == null ? Enumerable.Range(0, 3).Select(index => index == Enumerable.Range(0, 3).OrderByDescending(geometry.Extent).First() ? 1.0 : 0).ToArray()
                : Unit(longest.B.Zip(longest.A, (b, a) => b - a).ToArray());
            if (along[Geometry.Dominant(along)] < 0)
            {
                along = along.Select(value => -value).ToArray();
            }
            if (!tube && geometry.FaceNormal != null)
            {
                var normal = Unit(geometry.FaceNormal);
                up = Unit(Cross(normal, along));
            }
            else
            {
                var direction = along;
                var plane = geometry.Planes.Where(face => Math.Abs(Dot(Unit(face.Normal), direction)) < Geometry.ToleranceMetres)
                    .OrderByDescending(face => Math.Abs(face.Normal[1])).ThenByDescending(face => face.Area).FirstOrDefault();
                up = plane == null ? new[] { 0.0, 1.0, 0.0 } : Unit(plane.Normal);
                if (Math.Abs(Dot(up, along)) > ParallelLimit)
                {
                    up = new[] { 0.0, 0.0, 1.0 };
                }
            }
            if (up[Geometry.Dominant(up)] < 0)
            {
                up = up.Select(value => -value).ToArray();
            }
            double parallel = Dot(up, along);
            up = Unit(up.Zip(along, (value, x) => value - parallel * x).ToArray());
        }

        public static void SaveNamed(SldWorks application, ModelDoc2 model, string name, double[] right, double[] up)
        {
            int error = 0;
            application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
            var camera = (ModelView)model.ActiveView;
            model.DeleteNamedView("SG_" + name);
            camera.Orientation3 = (MathTransform)((MathUtility)application.GetMathUtility()).CreateTransform(Matrix(right, up));
            model.GraphicsRedraw2();
            model.NameView("SG_" + name);
        }
    }
}
