using System;
using System.Collections.Generic;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class EdgeGeometry
    {
        public string Kind;
        public double[] A, B, Center, Axis;
        public double Radius;
        public bool FullCircle;
    }

    public sealed class BoundaryGeometry
    {
        public bool Outer;
        public List<EdgeGeometry> Edges = new List<EdgeGeometry>();
    }

    public sealed class CylinderGeometry
    {
        public string ComponentType;
        public bool FullCircle;
        internal Face2 NativeFace;
        public double[] Origin, Axis;
        public double Radius, Low, High, Area;
        public bool Bore;
        public int Direction;
    }

    public sealed class ChamferGeometry
    {
        public EdgeGeometry Small, Large;
        public double Size, Angle;
    }

    public sealed class PlaneGeometry
    {
        public string ComponentKey;
        public double[] FaceBounds;
        public bool StructuralProfile;
        public double[] Origin, Normal;
        public double Area;
        public List<EdgeGeometry> Edges = new List<EdgeGeometry>();
        internal Face2 NativeFace;
    }

    public sealed class ConeGeometry
    {
        public double[] Origin, Axis;
        public double Radius, HalfAngle;
        public List<EdgeGeometry> Edges = new List<EdgeGeometry>();
    }

    public sealed class ModelDimensionInfo
    {
        public string Feature, FeatureType, Name;
        public int Type;
        public double Value;
    }

    public sealed class PartGeometry
    {
        public string Path, Family;
        public double[] Bounds, FaceNormal, SupportPoint;
        public int Axis;
        public double[] AxisOrigin;
        public List<CylinderGeometry> Cylinders = new List<CylinderGeometry>();
        public List<ChamferGeometry> Chamfers = new List<ChamferGeometry>();
        public List<PlaneGeometry> Planes = new List<PlaneGeometry>();
        public List<BoundaryGeometry> Boundaries = new List<BoundaryGeometry>();
        public List<double[]> Vertices = new List<double[]>();
        public List<EdgeGeometry> Edges = new List<EdgeGeometry>();
        public List<ConeGeometry> Cones = new List<ConeGeometry>();
        public List<ModelDimensionInfo> FeatureDimensions = new List<ModelDimensionInfo>();
        public List<AssemblyGap> AssemblyGaps = new List<AssemblyGap>();
        public List<AssemblyProfileGeometry> AssemblyProfiles = new List<AssemblyProfileGeometry>();
        public List<ThreadSpecification> AssemblyThreads = new List<ThreadSpecification>();
        public bool AxialAssembly;
        public bool BreakGeometryVerified = true;
        public List<BreakFaceGeometry> BreakFaces = new List<BreakFaceGeometry>();
        internal Body2[] NativeBodies;
        public double Extent(int axis)
        {
            return Bounds[axis + 3] - Bounds[axis];
        }
    }

    public static class Geometry
    {
        public const double ToleranceMetres = 0.000005;
        public const double AxisCosine = 0.999;
        public const double MinimumRadiusMetres = 0.0001;
        public static double Distance(double[] a, double[] b)
        {
            return Math.Sqrt(a.Zip(b, (x, y) => (x - y) * (x - y)).Sum());
        }

        public static int Dominant(double[] vector)
        {
            return Enumerable.Range(0, 3).OrderByDescending(index => Math.Abs(vector[index])).First();
        }

        public static string Key(double value)
        {
            return Math.Round(value / ToleranceMetres).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        public static int SketchAxis(double[] paperToSketch, int paperAxis)
        {
            return Math.Abs(paperToSketch[paperAxis * 3]) > Math.Abs(paperToSketch[paperAxis * 3 + 1]) ? 0 : 1;
        }

        public static string CylinderKey(CylinderGeometry cylinder)
        {
            return cylinder.Direction + "|" + string.Join("|", Enumerable.Range(0, 3).Where(index => index != cylinder.Direction).Select(index => Key(cylinder.Origin[index])));
        }

        internal static EdgeGeometry ReadEdge(Edge edge)
        {
            var result = new EdgeGeometry();
            var start = edge.GetStartVertex() as Vertex;
            var finish = edge.GetEndVertex() as Vertex;
            result.A = start == null ? null : start.GetPoint() as double[];
            result.B = finish == null ? null : finish.GetPoint() as double[];
            var curve = edge.GetCurve() as Curve;
            if (curve.IsCircle())
            {
                var parameters = (double[])curve.CircleParams;
                result.Kind = "circle";
                result.Center = parameters.Take(3).ToArray();
                result.Axis = parameters.Skip(3).Take(3).ToArray();
                result.Radius = parameters[6];
                result.FullCircle = start == null || finish == null || Distance(result.A, result.B) <= ToleranceMetres;
            }
            else
            {
                result.Kind = curve.IsLine() ? "line" : "curve";
            }

            return result;
        }

        public static PartGeometry Read(ModelDoc2 document, Body2[] selectedBodies = null)
        {
            var result = new PartGeometry
            {
                Path = document.GetPathName(),
                Family = "assembly"
            };
            if (document.GetType() == 2)
            {
                result.Bounds = ((AssemblyDoc)document).GetBox(0) as double[];
                result.Axis = 0;
                AssemblyGeometry.Read((AssemblyDoc)document, result);
                return result;
            }

            var part = (PartDoc)document;
            Console.WriteLine("GEOMETRY bodies");
            var bodies = selectedBodies == null ? part.GetBodies2(0, true) as object[] : selectedBodies.Cast<object>().ToArray();
            result.NativeBodies = selectedBodies;
            if (bodies == null || bodies.Length == 0)
            {
                throw new InvalidOperationException("No visible solid bodies.");
            }

            result.Bounds = new double[]
            {
                double.MaxValue,
                double.MaxValue,
                double.MaxValue,
                double.MinValue,
                double.MinValue,
                double.MinValue
            };
            Face2 cap = null;
            double capArea = 0;
            foreach (Body2 body in bodies)
            {
                Console.WriteLine("GEOMETRY bounds");
                // Bounding boxes are used only for family selection and view fit.
                // Manufacturing dimensions come from analytic faces and curves.
                var bodyBounds = (double[])body.GetBodyBox();
                for (int axis = 0; axis < 3; axis++)
                {
                    result.Bounds[axis + 3] = Math.Max(result.Bounds[axis + 3], bodyBounds[axis + 3]);
                    result.Bounds[axis] = Math.Min(result.Bounds[axis], bodyBounds[axis]);
                }

                Console.WriteLine("GEOMETRY faces");
                int breakFaceIndex = 0;
                string bodyIdentity = body.Name;
                int firstBreakFace = result.BreakFaces.Count;
                foreach (Face2 face in (object[])body.GetFaces())
                {
                    var surface = (Surface)face.GetSurface();
                    var breakBounds = (double[])face.GetBox();
                    double area = face.GetArea();
                    string faceIdentity = bodyIdentity + "|face:" + breakFaceIndex++;
                    if (surface.IsPlane())
                    {
                        var parameters = (double[])surface.PlaneParams;
                        var normal = parameters.Take(3).ToArray();
                        result.BreakFaces.Add(BreakFaceGeometry.FromAnalytic("plane", breakBounds, normal, area, 0, faceIdentity));
                        result.Planes.Add(new PlaneGeometry { Normal = normal, Origin = parameters.Skip(3).Take(3).ToArray(), Area = area, NativeFace = face, FaceBounds = breakBounds });
                        if (area > capArea)
                        {
                            cap = face;
                            capArea = area;
                        }
                    }
                    else if (surface.IsCylinder())
                    {
                        var parameters = (double[])surface.CylinderParams;
                        var breakFace = BreakFaceGeometry.FromAnalytic("cylinder", breakBounds, parameters.Skip(3).Take(3).ToArray(), area, parameters[6], faceIdentity);
                        result.BreakFaces.Add(breakFace);
                        var cylinder = new CylinderGeometry
                        {
                            Origin = parameters.Take(3).ToArray(),
                            Axis = parameters.Skip(3).Take(3).ToArray(),
                            Radius = parameters[6],
                            Area = area,
                            Bore = face.FaceInSurfaceSense(),
                            NativeFace = face
                        };
                        cylinder.Direction = Dominant(cylinder.Axis);
                        if (breakFace.Kind != "cylinder" && BreakFaceGeometry.CylinderStrip(face, cylinder.Axis))
                        {
                            breakFace.SetCylinderStrip(cylinder.Origin, cylinder.Radius, cylinder.Bore);
                        }
                        if (Math.Abs(cylinder.Axis[cylinder.Direction]) < AxisCosine)
                        {
                            result.BreakGeometryVerified = false;
                            continue;
                        }

                        var faceBounds = breakBounds;
                        cylinder.Low = faceBounds[cylinder.Direction];
                        cylinder.High = faceBounds[cylinder.Direction + 3];
                        result.Cylinders.Add(cylinder);
                    }
                    else if (surface.IsCone())
                    {
                        result.BreakFaces.Add(BreakFaceGeometry.FromAnalytic("other", breakBounds, null, area, 0, faceIdentity));
                        var parameters = (double[])surface.ConeParams2;
                        var cone = new ConeGeometry { Origin = parameters.Take(3).ToArray(), Axis = parameters.Skip(3).Take(3).ToArray(), Radius = parameters[6], HalfAngle = parameters[7] };
                        cone.Edges.AddRange(((object[])face.GetEdges()).Cast<Edge>().Select(ReadEdge));
                        result.Cones.Add(cone);
                        var circles = new List<EdgeGeometry>();
                        foreach (Edge edge in (object[])face.GetEdges())
                        {
                            var curve = (Curve)edge.GetCurve();
                            if (curve.IsCircle())
                            {
                                circles.Add(ReadEdge(edge));
                            }
                        }

                        if (circles.Count == 2)
                        {
                            var small = circles.OrderBy(edge => edge.Radius).First();
                            var large = circles.OrderByDescending(edge => edge.Radius).First();
                            double delta = large.Radius - small.Radius;
                            double axial = Distance(large.Center, small.Center);
                            if (delta > Geometry.ToleranceMetres && axial > Geometry.ToleranceMetres && delta <= 0.002 && Math.Abs(Math.Atan2(delta, axial) - Math.PI / 4) < 0.0001)
                            {
                                result.Chamfers.Add(new ChamferGeometry { Small = small, Large = large, Size = delta, Angle = Math.Atan2(delta, axial) });
                            }
                        }
                    }
                    else
                    {
                        result.BreakFaces.Add(BreakFaceGeometry.FromAnalytic("other", breakBounds, null, area, 0, faceIdentity));
                        result.BreakGeometryVerified = false;
                    }
                }
                int bodyAxis = Enumerable.Range(0, 3).OrderByDescending(axis => bodyBounds[axis + 3] - bodyBounds[axis]).First();
                var direction = new double[3];
                direction[bodyAxis] = 1;
                BreakFaceGeometry.FinalizeExtrusion(result.BreakFaces.Skip(firstBreakFace), direction);
            }

            if (cap != null)
            {
                result.FaceNormal = (double[])cap.Normal;
                var parameters = (double[])((Surface)cap.GetSurface()).PlaneParams;
                var normal = parameters.Take(3).ToArray();
                var origin = parameters.Skip(3).Take(3).ToArray();
                var coplanar = result.Planes.Where(plane => Math.Abs(plane.Normal.Zip(normal, (a, b) => a * b).Sum()) > AxisCosine && Math.Abs(Enumerable.Range(0, 3).Sum(axis => (plane.Origin[axis] - origin[axis]) * normal[axis])) < ToleranceMetres);
                foreach (var face in coplanar.Select(plane => plane.NativeFace))
                {
                    foreach (Loop2 loop in (object[])face.GetLoops())
                    {
                        var boundary = new BoundaryGeometry
                        {
                            Outer = loop.IsOuter()
                        };
                        foreach (Edge edge in (object[])loop.GetEdges())
                        {
                            boundary.Edges.Add(ReadEdge(edge));
                        }

                        result.Boundaries.Add(boundary);
                        result.Edges.AddRange(boundary.Edges);
                        foreach (var edge in boundary.Edges)
                        {
                            if (edge.A != null)
                            {
                                result.Vertices.Add(edge.A);
                            }

                            if (edge.B != null)
                            {
                                result.Vertices.Add(edge.B);
                            }
                        }
                    }
                }
            }

            var primary = result.Cylinders.GroupBy(CylinderKey).OrderByDescending(group => group.Sum(c => c.Area)).FirstOrDefault();
            int thin = Enumerable.Range(0, 3).OrderBy(result.Extent).First();
            bool roundBoundary = result.Boundaries.Any(loop => loop.Outer && loop.Edges.Count > 0 && loop.Edges.All(edge => edge.Kind == "circle"));
            bool toothed = result.Boundaries.Any(loop => loop.Outer && loop.Edges.Count > 40) && primary != null && result.Extent(thin) < result.Extent((thin + 1) % 3) * 0.5;
            bool turned = primary != null && primary.Any(c => !c.Bore) && Enumerable.Range(0, 3).Where(axis => axis != primary.First().Direction).All(axis => result.Extent(axis) <= primary.Max(c => c.Radius) * 2.05);
            if (primary != null && primary.Any(c => !c.Bore) && (roundBoundary || toothed || turned))
            {
                result.Axis = primary.First().Direction;
                result.AxisOrigin = primary.First().Origin;
                double diameter = primary.Max(c => c.Radius) * 2;
                double length = result.Extent(result.Axis);
                bool bore = primary.Any(c => c.Bore);
                result.Family = toothed && !roundBoundary ? "gear" : length > diameter * 2.5 ? "shaft" : length < diameter * 0.2 ? "disk" : bore ? "bushing" : "turned";
            }
            else
            {
                result.Axis = result.FaceNormal == null ? thin : Dominant(result.FaceNormal);
                result.AxisOrigin = result.Bounds.Take(3).ToArray();
                result.Family = result.Extent(result.Axis) < result.Extent((result.Axis + 1) % 3) * 0.4 ? "plate" : "solid";
            }

            if (result.Family == "shaft")
            {
                foreach (var plane in result.Planes.Where(plane => Math.Abs(plane.Normal[result.Axis]) < 1 - Geometry.AxisCosine))
                {
                    foreach (Edge edge in (object[])plane.NativeFace.GetEdges())
                    {
                        plane.Edges.Add(ReadEdge(edge));
                    }
                }
            }

            return result;
        }
    }
}
