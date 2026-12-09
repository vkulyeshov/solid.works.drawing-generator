using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class AssemblyProfileGeometry
    {
        public string ComponentKey;
        public double[] Normal;
        public BoundaryGeometry[] Boundaries;
        public double[] Bounds;
    }

    public sealed class AssemblyPitchGeometry
    {
        public double[] Center;
        public double Radius;
        public int Count;
    }

    public sealed class AssemblyGap
    {
        public int Axis;
        public double[] A, B;
        public double FaceArea;
    }

    public static class AssemblyGeometry
    {
        private const double MinimumAutomaticClearance = 0.002;
        private const int NormalComponentBody = 1;
        public static AssemblyGap[] Clearances(PartGeometry geometry)
        {
            var gaps = new System.Collections.Generic.List<AssemblyGap>();
            foreach (var first in geometry.Planes.Where(plane => plane.StructuralProfile && plane.ComponentKey != null && plane.FaceBounds != null))
            {
                int axis = Geometry.Dominant(first.Normal);
                if (first.Normal[axis] < Geometry.AxisCosine)
                {
                    continue;
                }
                foreach (var second in geometry.Planes.Where(plane => plane.StructuralProfile && plane.ComponentKey != null && plane.ComponentKey != first.ComponentKey && plane.FaceBounds != null && plane.Normal[axis] < -Geometry.AxisCosine))
                {
                    if (second.Origin[axis] - first.Origin[axis] < MinimumAutomaticClearance)
                    {
                        continue;
                    }
                    var perpendicular = Enumerable.Range(0, 3).Where(index => index != axis).ToArray();
                    if (!perpendicular.All(index => Math.Abs((first.FaceBounds[index + 3] - first.FaceBounds[index]) - (second.FaceBounds[index + 3] - second.FaceBounds[index])) < Geometry.ToleranceMetres * 4)
                        || Math.Min(first.Area, second.Area) < Math.Max(first.Area, second.Area) * 0.8)
                    {
                        continue;
                    }
                    if (!perpendicular.All(index => Math.Min(first.FaceBounds[index + 3], second.FaceBounds[index + 3]) - Math.Max(first.FaceBounds[index], second.FaceBounds[index]) > Geometry.ToleranceMetres))
                    {
                        continue;
                    }
                    var a = new double[3];
                    foreach (int index in perpendicular)
                    {
                        a[index] = (Math.Max(first.FaceBounds[index], second.FaceBounds[index]) + Math.Min(first.FaceBounds[index + 3], second.FaceBounds[index + 3])) / 2;
                    }
                    var b = (double[])a.Clone();
                    a[axis] = first.Origin[axis];
                    b[axis] = second.Origin[axis];
                    gaps.Add(new AssemblyGap { A = a, B = b, Axis = axis, FaceArea = Math.Min(first.Area, second.Area) });
                }
            }
            return gaps.GroupBy(gap => gap.Axis).Select(group => group.OrderByDescending(gap => gap.FaceArea).ThenBy(gap => Geometry.Distance(gap.A, gap.B)).First()).ToArray();
        }
        private static double[] Map(double[] point, double[] matrix, bool direction = false)
        {
            return Enumerable.Range(0, 3).Select(axis => point[0] * matrix[axis] + point[1] * matrix[axis + 3] + point[2] * matrix[axis + 6] + (direction ? 0 : matrix[axis + 9])).ToArray();
        }

        public static void Read(AssemblyDoc assembly, PartGeometry geometry)
        {
            double supportArea = 0;
            foreach (Component2 component in assembly.GetComponents(false) as object[] ?? new object[0])
            {
                if (component.IsSuppressed() || component.IsHidden(true) || component.Transform2 == null
                    || (component.GetChildren() as object[] ?? new object[0]).Length > 0)
                {
                    continue;
                }
                var matrix = (double[])((MathTransform)component.Transform2).ArrayData;
                object bodyInfo;
                int bodyIndex = 0;
                string componentGeometryKey = component.GetPathName() + "|" + component.ReferencedConfiguration;
                var componentBodies = component.GetBodies3(0, out bodyInfo) as object[] ?? new object[0];
                var bodyKinds = (bodyInfo as Array ?? new int[0]).Cast<object>().Select(value => Convert.ToInt32(value)).ToArray();
                foreach (Body2 body in componentBodies)
                {
                    bool normalBody = bodyIndex < bodyKinds.Length && bodyKinds[bodyIndex] == NormalComponentBody;
                    string bodyKey = componentGeometryKey + "|" + body.Name;
                    bodyIndex++;
                    if (!normalBody)
                    {
                        bodyKey += "|instance:" + component.Name2;
                    }
                    string orientationKey = string.Join(",", matrix.Take(9).Select(Geometry.Key));
                    int faceIndex = 0;
                    var box = (double[])body.GetBodyBox();
                    var extents = Enumerable.Range(0, 3).Select(axis => box[axis + 3] - box[axis]).ToArray();
                    int bodyAxis = Enumerable.Range(0, 3).OrderByDescending(axis => extents[axis]).First();
                    var localDirection = new double[3];
                    localDirection[bodyAxis] = 1;
                    var bodyDirection = Map(localDirection, matrix, true);
                    double middleExtent = extents.OrderBy(value => value).ElementAt(1);
                    bool plate = extents.Min() < middleExtent * 0.25;
                    bool rounded = false;
                    int firstPlane = geometry.Planes.Count;
                    int firstBreakFace = geometry.BreakFaces.Count;
                    foreach (Face2 face in body.GetFaces() as object[] ?? new object[0])
                    {
                        var surface = (Surface)face.GetSurface();
                        var localBox = (double[])face.GetBox();
                        var corners = Enumerable.Range(0, 8).Select(index => Map(Enumerable.Range(0, 3).Select(axis => localBox[axis + (((index >> axis) & 1) * 3)]).ToArray(), matrix)).ToArray();
                        var faceBounds = Enumerable.Range(0, 3).Select(axis => corners.Min(point => point[axis])).Concat(Enumerable.Range(0, 3).Select(axis => corners.Max(point => point[axis]))).ToArray();
                        double area = face.GetArea();
                        string sourceIdentity = bodyKey + "|face:" + faceIndex++ + "|rotation:" + orientationKey;
                        if (surface.IsPlane())
                        {
                            var parameters = (double[])surface.PlaneParams;
                            var localNormal = (double[])face.Normal;
                            var normal = Map(localNormal, matrix, true);
                            var origin = Map(parameters.Skip(3).Take(3).ToArray(), matrix);
                            var breakFace = BreakFaceGeometry.FromAnalytic("plane", faceBounds, normal, area, 0, sourceIdentity);
                            breakFace.SetComponentFrame(localBox, localNormal, matrix, component.Name2, bodyDirection);
                            geometry.BreakFaces.Add(breakFace);
                            geometry.Planes.Add(new PlaneGeometry { Origin = origin, Normal = normal, Area = area, ComponentKey = component.Name2, FaceBounds = faceBounds, NativeFace = face });
                            if (plate && Math.Abs(normal[1]) > Geometry.AxisCosine && area > supportArea)
                            {
                                supportArea = area;
                                geometry.SupportPoint = origin;
                            }
                        }
                        else if (surface.IsCylinder())
                        {
                            var parameters = (double[])surface.CylinderParams;
                            var axis = Map(parameters.Skip(3).Take(3).ToArray(), matrix, true);
                            var breakFace = BreakFaceGeometry.FromAnalytic("cylinder", faceBounds, axis, area, parameters[6], sourceIdentity);
                            geometry.BreakFaces.Add(breakFace);
                            int direction = Geometry.Dominant(axis);
                            if (Math.Abs(axis[direction]) < Geometry.AxisCosine)
                            {
                                geometry.BreakGeometryVerified = false;
                                continue;
                            }
                            bool bore = face.FaceInSurfaceSense();
                            if (breakFace.Kind != "cylinder" && BreakFaceGeometry.CylinderStrip(face, parameters.Skip(3).Take(3).ToArray()))
                            {
                                breakFace.SetCylinderStrip(Map(parameters.Take(3).ToArray(), matrix), parameters[6], bore);
                            }
                            breakFace.SetComponentFrame(localBox, null, matrix, component.Name2, bodyDirection);
                            rounded |= !bore && parameters[6] >= middleExtent * 0.4;
                            bool full = (face.GetEdges() as object[] ?? new object[0]).Cast<Edge>().Any(edge =>
                            {
                                var curve = edge.GetCurve() as Curve;
                                if (curve == null || !curve.IsCircle())
                                {
                                    return false;
                                }
                                var first = edge.GetStartVertex() as Vertex;
                                var last = edge.GetEndVertex() as Vertex;
                                return first == null || last == null || Geometry.Distance((double[])first.GetPoint(), (double[])last.GetPoint()) < Geometry.ToleranceMetres;
                            });
                            geometry.Cylinders.Add(new CylinderGeometry { Origin = Map(parameters.Take(3).ToArray(), matrix), Axis = axis, Direction = direction, Radius = parameters[6], Bore = bore, Area = area, FullCircle = full,
                                Low = faceBounds[direction], High = faceBounds[direction + 3], ComponentType = component.GetPathName().ToLowerInvariant() });
                        }
                        else if (surface.IsCone())
                        {
                            geometry.BreakFaces.Add(BreakFaceGeometry.FromAnalytic("other", faceBounds, null, area, 0, sourceIdentity));
                            geometry.BreakGeometryVerified = false;
                            rounded |= ((double[])surface.ConeParams2)[6] >= middleExtent * 0.3;
                        }
                        else
                        {
                            geometry.BreakFaces.Add(BreakFaceGeometry.FromAnalytic("other", faceBounds, null, area, 0, sourceIdentity));
                            geometry.BreakGeometryVerified = false;
                        }
                    }
                    BreakFaceGeometry.FinalizeExtrusion(geometry.BreakFaces.Skip(firstBreakFace), bodyDirection);
                    foreach (var plane in geometry.Planes.Skip(firstPlane))
                    {
                        plane.StructuralProfile = plate && !rounded;
                    }
                    var broadFace = geometry.Planes.Skip(firstPlane).Where(plane => plane.StructuralProfile).OrderByDescending(plane => plane.Area).FirstOrDefault();
                    if (broadFace != null)
                    {
                        var boundaries = (broadFace.NativeFace.GetLoops() as object[] ?? new object[0]).Cast<Loop2>().Select(loop => new BoundaryGeometry
                        {
                            Outer = loop.IsOuter(),
                            Edges = (loop.GetEdges() as object[] ?? new object[0]).Cast<Edge>().Select(edge =>
                            {
                                var value = Geometry.ReadEdge(edge);
                                if (value.A != null)
                                {
                                    value.A = Map(value.A, matrix);
                                }
                                if (value.B != null)
                                {
                                    value.B = Map(value.B, matrix);
                                }
                                if (value.Center != null)
                                {
                                    value.Center = Map(value.Center, matrix);
                                }
                                if (value.Axis != null)
                                {
                                    value.Axis = Map(value.Axis, matrix, true);
                                }
                                return value;
                            }).ToList()
                        }).ToArray();
                        var points = boundaries.SelectMany(boundary => boundary.Edges).SelectMany(edge => new[] { edge.A, edge.B }).Where(point => point != null).ToArray();
                        if (points.Length > 0)
                        {
                            geometry.AssemblyProfiles.Add(new AssemblyProfileGeometry { ComponentKey = component.Name2, Normal = broadFace.Normal, Boundaries = boundaries,
                                Bounds = Enumerable.Range(0, 3).Select(axis => points.Min(point => point[axis])).Concat(Enumerable.Range(0, 3).Select(axis => points.Max(point => point[axis]))).ToArray() });
                        }
                    }
                }
                if (geometry.AssemblyProfiles.Any(profile => profile.ComponentKey == component.Name2))
                {
                    var part = component.GetModelDoc2() as ModelDoc2;
                    if (part != null && part.GetType() == SwApi.PartDocument)
                    {
                        foreach (var thread in ManufacturingData.Read(part, ignored => { }, (ModelDoc2)assembly, component).Threads)
                        {
                            geometry.AssemblyThreads.Add(new ThreadSpecification { Center = Map(thread.Center, matrix), Axis = Map(thread.Axis, matrix, true), Radius = thread.Radius,
                                NominalDiameterMm = thread.NominalDiameterMm, Caption = thread.Caption });
                        }
                    }
                }
            }
            var primary = geometry.Cylinders.Where(cylinder => !cylinder.Bore).GroupBy(Geometry.CylinderKey).OrderByDescending(group => group.Sum(cylinder => cylinder.Area)).FirstOrDefault();
            if (primary != null)
            {
                geometry.Axis = primary.First().Direction;
                geometry.AxisOrigin = primary.First().Origin;
                geometry.AxialAssembly = primary.Max(cylinder => cylinder.Radius) >= Enumerable.Range(0, 3).Where(axis => axis != geometry.Axis).Min(axis => geometry.Extent(axis)) * 0.15;
            }
            geometry.AssemblyGaps.AddRange(Clearances(geometry));
        }

        public static CylinderGeometry[] MatingDiameters(PartGeometry geometry)
        {
            var axial = geometry.Cylinders.Where(cylinder => cylinder.Direction == geometry.Axis
                && Geometry.CylinderKey(cylinder) == Geometry.CylinderKey(new CylinderGeometry { Direction = geometry.Axis, Origin = geometry.AxisOrigin })).ToArray();
            var outside = axial.Where(cylinder => !cylinder.Bore && axial.Any(other => other.Bore && other.ComponentType != cylinder.ComponentType
                && Math.Abs(other.Radius - cylinder.Radius) < Geometry.ToleranceMetres)).OrderByDescending(cylinder => cylinder.Area).FirstOrDefault();
            if (outside == null)
            {
                return new CylinderGeometry[0];
            }
            var bore = axial.Where(cylinder => cylinder.Bore && cylinder.ComponentType == outside.ComponentType).OrderBy(cylinder => cylinder.Radius).FirstOrDefault();
            return new[] { outside, bore }.Where(cylinder => cylinder != null).ToArray();
        }

        public static AssemblyPitchGeometry PitchPattern(PartGeometry geometry)
        {
            var patterns = new System.Collections.Generic.List<AssemblyPitchGeometry>();
            var axes = Enumerable.Range(0, 3).Where(axis => axis != geometry.Axis).ToArray();
            var groups = geometry.Cylinders.Where(cylinder => cylinder.Direction == geometry.Axis && cylinder.Bore && !cylinder.FullCircle)
                .GroupBy(cylinder => cylinder.ComponentType + "|" + Geometry.Key(cylinder.Radius));
            foreach (var group in groups)
            {
                var members = group.GroupBy(Geometry.CylinderKey).Select(items => items.First()).ToArray();
                if (members.Length < 6)
                {
                    continue;
                }
                var center = Enumerable.Range(0, 3).Select(axis => members.Average(cylinder => cylinder.Origin[axis])).ToArray();
                var distances = members.Select(cylinder => Math.Sqrt(axes.Sum(axis => Math.Pow(cylinder.Origin[axis] - center[axis], 2)))).ToArray();
                double outside = geometry.Cylinders.Where(cylinder => cylinder.ComponentType == members[0].ComponentType && !cylinder.Bore && cylinder.Direction == geometry.Axis
                    && axes.All(axis => Math.Abs(cylinder.Origin[axis] - center[axis]) < Geometry.ToleranceMetres)).Select(cylinder => cylinder.Radius).DefaultIfEmpty(0).Max();
                if (distances.Min() <= Geometry.ToleranceMetres || distances.Max() - distances.Min() >= Geometry.ToleranceMetres || distances.Max() > outside + Geometry.ToleranceMetres)
                {
                    continue;
                }
                var angles = members.Select(cylinder => Math.Atan2(cylinder.Origin[axes[1]] - center[axes[1]], cylinder.Origin[axes[0]] - center[axes[0]])).OrderBy(angle => angle).ToArray();
                double pitch = 2 * Math.PI / angles.Length;
                if (Enumerable.Range(0, angles.Length).Any(index => Math.Abs((index + 1 == angles.Length ? angles[0] + 2 * Math.PI : angles[index + 1]) - angles[index] - pitch) > 0.0001))
                {
                    continue;
                }
                patterns.Add(new AssemblyPitchGeometry { Center = center, Radius = distances.Average(), Count = members.Length });
            }
            return patterns.OrderByDescending(pattern => pattern.Radius).FirstOrDefault();
        }

        public static ProfileSpan[] MountingSlots(AssemblyProfileGeometry profile)
        {
            return profile.Boundaries.Where(ProfilePlanner.Slot).GroupBy(slot =>
            {
                var arcs = slot.Edges.Where(edge => edge.Kind == "circle").ToArray();
                return Geometry.Key(arcs[0].Radius) + "|" + Geometry.Key(Geometry.Distance(arcs[0].Center, arcs[1].Center))
                    + "|" + Geometry.Dominant(arcs[0].Center.Zip(arcs[1].Center, (a, b) => a - b).ToArray());
            }).SelectMany(group => MountingSlotFamily(group.ToArray(), profile.Normal)).ToArray();
        }

        public static ProfileSpan[] SupportProjections(PartGeometry geometry)
        {
            var spans = new System.Collections.Generic.List<ProfileSpan>();
            foreach (var support in geometry.AssemblyProfiles.Where(profile => profile.Boundaries != null && profile.Boundaries.Any(ProfilePlanner.Slot)))
            {
                int axis = Geometry.Dominant(support.Normal);
                var planes = geometry.Planes.Where(plane => plane.ComponentKey == support.ComponentKey && Math.Abs(plane.Normal[axis]) > Geometry.AxisCosine).ToArray();
                if (planes.Length < 2)
                {
                    continue;
                }
                double low = planes.Min(plane => plane.Origin[axis]), high = planes.Max(plane => plane.Origin[axis]);
                bool below = (geometry.Bounds[axis] + geometry.Bounds[axis + 3]) / 2 < (low + high) / 2;
                double underside = below ? high : low;
                foreach (var profile in geometry.AssemblyProfiles.Where(profile => profile.ComponentKey != support.ComponentKey))
                {
                    double tip = profile.Bounds[axis + (below ? 3 : 0)];
                    if ((tip - underside) * (below ? 1 : -1) < MinimumAutomaticClearance)
                    {
                        continue;
                    }
                    var a = Enumerable.Range(0, 3).Select(index => (profile.Bounds[index] + profile.Bounds[index + 3]) / 2).ToArray();
                    var b = (double[])a.Clone();
                    a[axis] = underside;
                    b[axis] = tip;
                    spans.Add(new ProfileSpan { A = a, B = b, Axis = axis, Role = "support-underhang" });
                }
            }
            return spans.ToArray();
        }

        private static ProfileSpan[] MountingSlotFamily(BoundaryGeometry[] slots, double[] normal)
        {
            if (slots.Length == 0)
            {
                return new ProfileSpan[0];
            }
            var spans = new System.Collections.Generic.List<ProfileSpan>();
            var arcs = slots[0].Edges.Where(edge => edge.Kind == "circle").ToArray();
            int run = Geometry.Dominant(arcs[0].Center.Zip(arcs[1].Center, (a, b) => a - b).ToArray());
            if (Math.Abs(arcs[0].Center[run] - arcs[1].Center[run]) < Geometry.Distance(arcs[0].Center, arcs[1].Center) * Geometry.AxisCosine
                || run == Geometry.Dominant(normal))
            {
                return new ProfileSpan[0];
            }
            int across = Enumerable.Range(0, 3).Single(axis => axis != run && axis != Geometry.Dominant(normal));
            var center = arcs[0].Center.Zip(arcs[1].Center, (a, b) => (a + b) / 2).ToArray();
            // Keep the width row clear of pitch witness lines starting at the slot centre.
            center[run] += Math.Abs(arcs[0].Center[run] - arcs[1].Center[run]) / 4;
            var aPoint = (double[])center.Clone();
            var bPoint = (double[])center.Clone();
            aPoint[across] -= arcs[0].Radius;
            bPoint[across] += arcs[0].Radius;
            spans.Add(new ProfileSpan { A = aPoint, B = bPoint, Axis = across, Role = "mounting-slot-width", Internal = true });
            spans.Add(new ProfileSpan { A = arcs[0].Center, B = arcs[1].Center, Axis = run, Role = "mounting-slot-straight-length" });
            var centers = slots.Select(slot => slot.Edges.Where(edge => edge.Kind == "circle").Select(edge => edge.Center).Aggregate(new double[3], (sum, point) => sum.Zip(point, (a, b) => a + b / 2).ToArray())).OrderBy(point => point[across]).ToArray();
            if (centers.Length > 1 && Math.Abs(centers.Last()[across] - centers.First()[across]) >= MinimumAutomaticClearance)
            {
                spans.Add(new ProfileSpan { A = centers.First(), B = centers.Last(), Axis = across, Role = "mounting-slot-pitch" });
            }
            return spans.ToArray();
        }
    }
}
