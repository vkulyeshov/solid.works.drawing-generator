using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Globalization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class ThreadSpecification
    {
        public double[] Center;
        public double[] Axis;
        public double Radius;
        public double NominalDiameterMm;
        public string Caption;

        public bool Matches(double[] center, double radius, int direction)
        {
            return Center != null && Axis != null && Math.Abs(Axis[direction]) >= Geometry.AxisCosine
                && Math.Abs(Radius - radius) < Geometry.ToleranceMetres
                && Enumerable.Range(0, 3).Where(axis => axis != direction).All(axis => Math.Abs(Center[axis] - center[axis]) < Geometry.ToleranceMetres);
        }
    }

    public sealed class ManufacturingData
    {
        public const string DefaultGeneralTolerances = "Невказані граничні відхилення лінійних розмірів: H14; h14; ±IT14/2.";
        public string Material;
        public List<string> Requirements = new List<string>();
        public List<ThreadSpecification> Threads = new List<ThreadSpecification>();

        public static string ThreadCaption(string value)
        {
            var match = Regex.Match(value ?? "", @"(?<![\p{L}\d])[MМ]\s*\d+(?:[.,]\d+)?(?:\s*[xх×]\s*\d+(?:[.,]\d+)?)?(?:\s*[-–]\s*\d+[A-Za-zА-Яа-я](?:\d+[A-Za-zА-Яа-я])?)?", RegexOptions.IgnoreCase);
            return match.Success ? Regex.Replace(match.Value, @"\s+", "").Replace('М', 'M').Replace('м', 'M').Replace('m', 'M').Replace('x', '×').Replace('X', '×').Replace('х', '×').Replace('Х', '×').Replace('–', '-') : "";
        }

        public static void ApplyGeneralTolerances(ICollection<string> requirements, string supplied)
        {
            string statement = string.IsNullOrWhiteSpace(supplied) ? DefaultGeneralTolerances : supplied.Trim();
            if (!requirements.Contains(statement))
            {
                requirements.Add(statement);
            }
        }

        private static string Property(ModelDoc2 model, params string[] names)
        {
            string configuration = ((Configuration)model.ConfigurationManager.ActiveConfiguration).Name;
            foreach (string scope in new[] { configuration, "" })
            {
                var manager = model.Extension.CustomPropertyManager[scope];
                foreach (string name in names)
                {
                    string raw, resolved;
                    manager.Get4(name, false, out raw, out resolved);
                    string value = string.IsNullOrWhiteSpace(resolved) ? raw : resolved;
                    if (!string.IsNullOrWhiteSpace(value))
                    {
                        return value.Trim();
                    }
                }
            }
            return "";
        }

        private static IEnumerable<Feature> Features(Feature first, bool children, ISet<string> seen)
        {
            var chain = new HashSet<string>();
            for (var feature = first; feature != null; feature = (children ? feature.GetNextSubFeature() : feature.GetNextFeature()) as Feature)
            {
                string key = feature.Name + "|" + feature.GetTypeName2();
                if (!chain.Add(key))
                {
                    break;
                }
                if (!seen.Add(key))
                {
                    continue;
                }
                yield return feature;
                foreach (var child in Features(feature.GetFirstSubFeature() as Feature, true, seen))
                {
                    yield return child;
                }
            }
        }

        public static ManufacturingData Read(ModelDoc2 model, Action<string> log, ModelDoc2 selectionOwner = null, Component2 component = null)
        {
            var result = new ManufacturingData();
            result.Material = Property(model, "MaterialSpecification", "Матеріал", "Материал", "Material");
            foreach (var aliases in new[]
            {
                new[] { "TechnicalRequirements", "Технічні вимоги", "Технические требования" },
                new[] { "SurfaceFinish", "Roughness", "Шорсткість", "Шероховатость" },
                new[] { "HeatTreatment", "Термообробка", "Термообработка" },
                new[] { "Hardness", "Твердість", "Твердость" },
                new[] { "Coating", "Покриття", "Покрытие" },
                new[] { "Stock", "Заготовка" }
            })
            {
                string value = Property(model, aliases);
                if (value.Length > 0 && !result.Requirements.Contains(value))
                {
                    result.Requirements.Add(value);
                }
            }
            ApplyGeneralTolerances(result.Requirements, Property(model, "GeneralTolerances", "Загальні допуски", "Общие допуски"));
            if (model.GetType() != SwApi.PartDocument)
            {
                return result;
            }
            // AccessSelections rolls the feature tree back. Snapshot traversal before inspecting definitions.
            foreach (var feature in Features(model.FirstFeature() as Feature, false, new HashSet<string>()).ToArray())
            {
                if (feature.GetTypeName2() != "CosmeticThread" || feature.IsSuppressed())
                {
                    continue;
                }
                var data = feature.GetDefinition() as CosmeticThreadFeatureData;
                if (data == null || !data.AccessSelections(selectionOwner ?? model, component))
                {
                    continue;
                }
                try
                {
                    var edge = data.Edge as Edge;
                    var curve = edge == null ? null : edge.GetCurve() as Curve;
                    string caption = data.ThreadCallout;
                    if (string.IsNullOrWhiteSpace(caption))
                    {
                        caption = data.Size;
                    }
                    caption = ThreadCaption(caption);
                    if (curve != null && curve.IsCircle() && caption.Length > 0)
                    {
                        var circle = (double[])curve.CircleParams;
                        double nominal = double.Parse(Regex.Match(caption, @"\d+(?:[.,]\d+)?").Value.Replace(',', '.'), CultureInfo.InvariantCulture);
                        string supplied = Property(model, "ThreadCallout_M" + nominal.ToString(CultureInfo.InvariantCulture));
                        if (supplied.Length > 0 && ThreadCaption(supplied).Length > 0)
                        {
                            caption = ThreadCaption(supplied);
                        }
                        result.Threads.Add(new ThreadSpecification { Center = circle.Take(3).ToArray(), Axis = circle.Skip(3).Take(3).ToArray(), Radius = circle[6], Caption = caption, NominalDiameterMm = nominal });
                        log("SPEC thread=" + caption.Trim() + "; feature=" + feature.GetTypeName2());
                    }
                }
                finally
                {
                    data.ReleaseSelectionAccess();
                }
            }
            return result;
        }
    }
}
