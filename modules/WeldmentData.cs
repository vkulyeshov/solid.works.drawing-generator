using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class WeldmentItem
    {
        public int Position, Quantity;
        public string Group, Description, Material, Angle1, Angle2;
        public string[] BodyNames;
        public double? LengthMm, ThicknessMm;
        public bool Tube, SheetMetal, StandardProfile;
        internal Body2[] NativeBodies;
        internal string SideView, EndView, PlanView;
        internal double[] LongDirection, UpDirection;
    }

    public sealed class WeldmentData
    {
        private const string CutListFeature = "CutListFolder";
        private static readonly CultureInfo DrawingCulture = CultureInfo.GetCultureInfo("uk-UA");
        public string Model, Configuration;
        public List<WeldmentItem> Items = new List<WeldmentItem>();
        public bool IsMultibody { get { return Items.Sum(item => item.Quantity) > 1; } }

        public static string UsableValue(string raw, string resolved)
        {
            string value = string.IsNullOrWhiteSpace(resolved) ? raw : resolved;
            if (string.IsNullOrWhiteSpace(value) || value.Contains("@@") || value.Contains("$PRP")
                || value.IndexOf("SW-", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "";
            }
            return value.Trim().Trim('"');
        }

        public static double? Number(string value)
        {
            var match = Regex.Match(value ?? "", @"[-+]?\d+(?:[.,]\d+)?");
            double number;
            return match.Success && double.TryParse(match.Value.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out number)
                ? (double?)number : null;
        }

        private static string Property(CustomPropertyManager manager, params string[] names)
        {
            foreach (string name in names)
            {
                string raw, resolved;
                manager.Get4(name, true, out raw, out resolved);
                string value = UsableValue(raw, resolved);
                if (value.Length > 0)
                {
                    return value;
                }
            }
            return "";
        }

        public static string LocalizeMaterial(string material)
        {
            switch ((material ?? "").Trim())
            {
                case "Простая углеродистая сталь":
                case "Plain Carbon Steel": return "Звичайна вуглецева сталь";
                case "1023 Carbon Steel Sheet (SS)": return "Сталь 1023, лист";
                default: return material ?? "";
            }
        }

        public static string Format(double? value)
        {
            return value.HasValue ? value.Value.ToString("0.###", DrawingCulture) : "—";
        }

        public static double[] RectangularProfile(string description)
        {
            var match = Regex.Match(description ?? "", @"(?<a>\d+(?:[.,]\d+)?)\s*[×xхХX]\s*(?<b>\d+(?:[.,]\d+)?)\s*[×xхХX]\s*(?<t>\d+(?:[.,]\d+)?)");
            if (!match.Success)
            {
                return null;
            }
            return new[] { "a", "b", "t" }.Select(key => Number(match.Groups[key].Value).Value).ToArray();
        }

        public static string Angle(string value)
        {
            var numbers = Regex.Matches(value ?? "", @"\d+(?:[.,]\d+)?").Cast<Match>()
                .Select(match => double.Parse(match.Value.Replace(',', '.'), CultureInfo.InvariantCulture)).ToArray();
            if (numbers.Length == 0)
            {
                return "—";
            }
            double degrees = numbers[0] + (numbers.Length > 1 ? numbers[1] / 60 : 0) + (numbers.Length > 2 ? numbers[2] / 3600 : 0);
            return degrees.ToString("0.###", DrawingCulture) + "°";
        }

        public static WeldmentData Read(ModelDoc2 model, Action<string> log)
        {
            var data = new WeldmentData { Model = model.GetPathName(), Configuration = ((Configuration)model.ConfigurationManager.ActiveConfiguration).Name };
            if (model.GetType() != SwApi.PartDocument)
            {
                return data;
            }
            var visible = new HashSet<string>((((PartDoc)model).GetBodies2(0, true) as object[] ?? new object[0]).Cast<Body2>().Select(body => body.Name));
            var seen = new HashSet<string>();
            foreach (Feature feature in model.FeatureManager.GetFeatures(false) as object[] ?? new object[0])
            {
                if (feature.GetTypeName2() != CutListFeature || !seen.Add(feature.Name))
                {
                    continue;
                }
                var folder = feature.GetSpecificFeature2() as BodyFolder;
                var bodies = folder == null ? new Body2[0] : (folder.GetBodies() as object[] ?? new object[0]).Cast<Body2>()
                    .Where(body => visible.Contains(body.Name)).ToArray();
                if (bodies.Length == 0)
                {
                    continue;
                }
                var manager = feature.CustomPropertyManager;
                string description = Property(manager, "Description", "DESCRIPTION", "Найменування", "Наименование");
                // Localized user descriptions take priority over generic library captions.
                string supplied = Property(manager, "Найменування", "Наименование");
                if (supplied.Length > 0)
                {
                    description = supplied;
                }
                double? thickness = Number(Property(manager, "Sheet Metal Thickness", "Товщина листового металу", "Толщина листового металла"));
                bool sheet = thickness.HasValue && thickness.Value > 0;
                if (description.Length == 0 || string.Equals(description, "Sheet", StringComparison.OrdinalIgnoreCase))
                {
                    description = sheet ? "Листовий елемент, t=" + Format(thickness) + " мм" : "Елемент " + feature.Name;
                }
                var item = new WeldmentItem
                {
                    Group = feature.Name,
                    Description = description.Replace('х', '×').Replace('Х', '×'),
                    Material = LocalizeMaterial(Property(manager, "MATERIAL", "Material", "Матеріал", "Материал")),
                    LengthMm = Number(Property(manager, "LENGTH", "Довжина", "Длина")),
                    ThicknessMm = thickness,
                    SheetMetal = sheet,
                    Tube = Regex.IsMatch(description, @"труба|\bpipe\b|\btube\b", RegexOptions.IgnoreCase),
                    Angle1 = Angle(Property(manager, "ANGLE1", "Кут1", "Угол1")),
                    Angle2 = Angle(Property(manager, "ANGLE2", "Кут2", "Угол2")),
                    Quantity = bodies.Length,
                    BodyNames = bodies.Select(body => body.Name).ToArray(),
                    NativeBodies = bodies
                };
                // A sheet's generic LENGTH=1 is a library unit, not its cut length.
                if (sheet)
                {
                    item.LengthMm = null;
                }
                double? suppliedQuantity = Number(Property(manager, "QUANTITY", "Кількість", "Количество"));
                if (suppliedQuantity.HasValue && Math.Abs(suppliedQuantity.Value - item.Quantity) > Geometry.ToleranceMetres)
                {
                    log("CUT LIST quantity differs from visible body count: " + feature.Name + "; property=" + suppliedQuantity + "; bodies=" + item.Quantity);
                }
                data.Items.Add(item);
            }
            data.Items = data.Items.OrderBy(item => item.Tube ? 0 : 1).ThenBy(item => item.Description, StringComparer.OrdinalIgnoreCase)
                .ThenByDescending(item => item.LengthMm ?? 0).ThenBy(item => item.Group, StringComparer.Ordinal).ToList();
            for (int index = 0; index < data.Items.Count; index++)
            {
                data.Items[index].Position = index + 1;
            }
            if (data.Items.Count > 0)
            {
                log("CUT LIST " + Path.GetFileName(data.Model) + "; groups=" + data.Items.Count + "; bodies=" + data.Items.Sum(item => item.Quantity));
            }
            return data;
        }
    }
}
