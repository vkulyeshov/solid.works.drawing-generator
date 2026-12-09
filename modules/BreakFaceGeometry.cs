using System;
using System.Linq;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    // Uses the existing analytic face inventory without another COM traversal.
    public sealed class BreakFaceGeometry
    {
        private const double RectangleAreaTolerance = 0.000000001;
        private const double ExactAxisTolerance = 0.000000001;
        public double[] Bounds, Normal;
        public double[] PatternBounds, SweepDirection;
        public string PatternFrame;
        public bool Cylindrical;
        public string Kind, Shape;
        public double Area;

        internal static bool CylinderStrip(Face2 face, double[] localAxis)
        {
            var edges = face.GetEdges() as object[] ?? new object[0];
            if (edges.Length != 4)
            {
                return false;
            }
            int lines = 0, circles = 0;
            foreach (Edge edge in edges)
            {
                var curve = (Curve)edge.GetCurve();
                double[] direction;
                if (curve.IsLine())
                {
                    direction = ((double[])curve.LineParams).Skip(3).Take(3).ToArray();
                    lines++;
                }
                else if (curve.IsCircle())
                {
                    direction = ((double[])curve.CircleParams).Skip(3).Take(3).ToArray();
                    circles++;
                }
                else
                {
                    return false;
                }
                if (Math.Abs(direction.Zip(localAxis, (a, b) => a * b).Sum()) < Geometry.AxisCosine)
                {
                    return false;
                }
            }
            return lines == 2 && circles == 2;
        }

        internal void SetCylinderStrip(double[] origin, double radius, bool bore)
        {
            int direction = Geometry.Dominant(Normal);
            Kind = "cylinder";
            Shape = "strip:" + Geometry.Key(radius) + "|" + bore + "|" + Geometry.Key(Area / (Bounds[direction + 3] - Bounds[direction]))
                + "|" + string.Join(",", Enumerable.Range(0, 3).Where(axis => axis != direction).Select(axis => Geometry.Key(origin[axis] - Bounds[axis])));
        }

        internal static BreakFaceGeometry FromAnalytic(string kind, double[] bounds, double[] normal, double area, double radius, string sourceIdentity)
        {
            var face = new BreakFaceGeometry { Bounds = bounds, Normal = normal, Area = area, Kind = kind == "plane" ? "plane" : "copy", Shape = sourceIdentity, Cylindrical = kind == "cylinder" };
            if (normal == null)
            {
                return face;
            }
            int direction = Geometry.Dominant(normal);
            bool aligned = Math.Abs(Math.Abs(normal[direction]) - 1) <= ExactAxisTolerance;
            double rectangleArea = Enumerable.Range(0, 3).Where(axis => axis != direction)
                .Aggregate(1.0, (product, axis) => product * (bounds[axis + 3] - bounds[axis]));
            if (kind == "plane" && aligned && Math.Abs(area - rectangleArea) <= RectangleAreaTolerance)
            {
                // A planar face filling its bounding rectangle has no inner cutout.
                face.Shape = "rectangle";
            }
            if (kind == "cylinder" && aligned && Math.Abs(area - 2 * Math.PI * radius * (bounds[direction + 3] - bounds[direction])) <= RectangleAreaTolerance)
            {
                face.Kind = "cylinder";
                face.Shape = "full-cylinder:" + Geometry.Key(radius);
            }
            return face;
        }

        public string TranslationKey(int axis)
        {
            var coordinates = PatternBounds ?? Bounds;
            return PatternFrame + "|" + Kind + "|" + Geometry.Key(Area) + "|" + string.Join(",", Enumerable.Range(0, 3)
                .SelectMany(index => new[] { Geometry.Key(coordinates[index + 3] - coordinates[index]), index == axis ? "*" : Geometry.Key(coordinates[index]) }))
                + "|" + (Normal == null ? "" : string.Join(",", Normal.Select(Geometry.Key))) + "|" + Shape;
        }

        internal void SetComponentFrame(double[] localBounds, double[] localNormal, double[] matrix, string frame, double[] bodyDirection)
        {
            PatternFrame = frame;
            PatternBounds = new double[6];
            for (int axis = 0; axis < 3; axis++)
            {
                int local = Enumerable.Range(0, 3).OrderByDescending(index => Math.Abs(matrix[index * 3 + axis])).First();
                double sign = Math.Sign(matrix[local * 3 + axis]);
                PatternBounds[axis] = localBounds[local + (sign < 0 ? 3 : 0)] * sign;
                PatternBounds[axis + 3] = localBounds[local + (sign < 0 ? 0 : 3)] * sign;
            }
            if (Kind == "plane" && localNormal != null
                && FromAnalytic("plane", localBounds, localNormal, Area, 0, Shape).Shape == "rectangle")
            {
                Shape = "rectangle";
            }
            if (Normal != null && ((Kind == "plane" && Math.Abs(Normal.Zip(bodyDirection, (a, b) => a * b).Sum()) <= Geometry.ToleranceMetres)
                || (Cylindrical && Math.Abs(Normal.Zip(bodyDirection, (a, b) => a * b).Sum()) >= Geometry.AxisCosine)))
            {
                // A mitered end changes the trim, not the extrusion's interior.
                // All transverse faces remain in the inventory to protect local cuts.
                SweepDirection = bodyDirection;
            }
        }

        internal static void FinalizeExtrusion(IEnumerable<BreakFaceGeometry> source, double[] direction)
        {
            var faces = source.ToArray();
            if (faces.Length == 0)
            {
                return;
            }
            int axis = Geometry.Dominant(direction);
            // Preserve local cut faces while recognizing every unchanged lateral
            // surface, including those encountered after a mitered end face.
            foreach (var face in faces.Where(face => face.Normal != null))
            {
                double dot = Math.Abs(face.Normal.Zip(direction, (a, b) => a * b).Sum());
                if ((face.Kind == "plane" && dot <= Geometry.ToleranceMetres) || (face.Cylindrical && dot >= Geometry.AxisCosine))
                {
                    face.SweepDirection = direction;
                }
            }
            var box = Enumerable.Range(0, 3).Select(index => faces.Min(face => (face.PatternBounds ?? face.Bounds)[index]))
                .Concat(Enumerable.Range(0, 3).Select(index => faces.Max(face => (face.PatternBounds ?? face.Bounds)[index + 3]))).ToArray();
            var caps = new List<BreakFaceGeometry>();
            foreach (var face in faces)
            {
                if (face.Normal == null)
                {
                    return;
                }
                double dot = Math.Abs(face.Normal.Zip(direction, (a, b) => a * b).Sum());
                if ((face.Kind == "plane" && dot <= Geometry.ToleranceMetres) || (face.Cylindrical && dot >= Geometry.AxisCosine))
                {
                    face.SweepDirection = direction;
                    if (face.Cylindrical && face.Kind != "cylinder")
                    {
                        // A trim without a verified constant arc cannot establish
                        // a congruent end profile for another body.
                        return;
                    }
                    continue;
                }
                var bounds = face.PatternBounds ?? face.Bounds;
                if (face.Kind != "plane" || dot < Geometry.AxisCosine || bounds[axis + 3] - bounds[axis] > Geometry.ToleranceMetres
                    || (Math.Abs(bounds[axis] - box[axis]) > Geometry.ToleranceMetres && Math.Abs(bounds[axis] - box[axis + 3]) > Geometry.ToleranceMetres))
                {
                    return;
                }
                caps.Add(face);
            }
            if (caps.Count < 2)
            {
                return;
            }
            // For a complete straight extrusion, the analytic lateral surfaces
            // determine the end profile, including its inner loops and corner radii.
            var descriptions = faces.Except(caps).Select(face =>
            {
                var bounds = face.PatternBounds ?? face.Bounds;
                return face.Kind + "|" + face.Cylindrical + "|" + Geometry.Key(face.Area) + "|" + string.Join(",", face.Normal.Select(Geometry.Key))
                    + "|" + (face.Cylindrical ? face.Shape : "")
                    + "|" + string.Join(",", Enumerable.Range(0, 3).SelectMany(index => new[] { Geometry.Key(bounds[index] - box[index]), Geometry.Key(bounds[index + 3] - box[index]) }));
            }).OrderBy(value => value);
            string profile;
            using (var hash = System.Security.Cryptography.SHA256.Create())
            {
                profile = BitConverter.ToString(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(string.Join(";", descriptions))));
            }
            foreach (var cap in caps)
            {
                cap.Shape = "extrusion-cap:" + profile;
            }
        }
    }
}
