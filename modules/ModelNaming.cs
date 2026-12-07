using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class ModelNaming
    {
        // Accept any filename starting with a digit, independent of designation format.
        public const string DefaultPattern = @"^\d";
        private readonly Regex designation;

        public ModelNaming(string pattern = DefaultPattern)
        {
            if (string.IsNullOrWhiteSpace(pattern))
            {
                throw new ArgumentException("The designation pattern cannot be empty.");
            }

            designation = new Regex(pattern, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        }

        public bool HasDesignation(string path)
        {
            Match match = designation.Match(Stem(path).Trim());
            return match.Success && match.Index == 0;
        }

        public static string Prefix(string path)
        {
            return Regex.Match(Stem(path), @"^\d+(?:[.\-_/]\d+)*").Value;
        }

        public static string Stem(string path)
        {
            string name = Path.GetFileName(path ?? "");
            string extension = Path.GetExtension(name);
            if (extension.Equals(".sldprt", StringComparison.OrdinalIgnoreCase) || extension.Equals(".sldasm", StringComparison.OrdinalIgnoreCase) || extension.Equals(".slddrw", StringComparison.OrdinalIgnoreCase))
            {
                return Path.GetFileNameWithoutExtension(name);
            }

            return name;
        }
    }

    public sealed class StandardProduct
    {
        public string Name, Path, Configuration;
        public int Quantity;
        public int ItemNumber;
        public bool Missing;
        public bool CachedGeometry;
        public string RecoveredPath;
    }

    public static class AssemblyInventory
    {
        public static StandardProduct[] GroupMissing(IEnumerable<StandardProduct> items)
        {
            return items.Where(item => item.Missing).GroupBy(item => (item.Path ?? item.Name) + "|" + item.Configuration, StringComparer.OrdinalIgnoreCase)
                .Select(group => new StandardProduct
                {
                    Name = group.First().Name,
                    Path = group.First().Path,
                    Configuration = group.First().Configuration,
                    Quantity = group.Sum(item => item.Quantity),
                    Missing = true
                }).OrderBy(item => item.Name, StringComparer.OrdinalIgnoreCase).ToArray();
        }

        public static StandardProduct[] MissingTopLevel(ModelDoc2 model, string snapshot)
        {
            var components = ((AssemblyDoc)model).GetComponents(true) as object[];
            var missing = new List<StandardProduct>();
            if (components == null)
            {
                return missing.ToArray();
            }

            foreach (Component2 component in components)
            {
                string path = component.GetPathName();
                if (component.IsVirtual || component.ExcludeFromBOM || File.Exists(System.IO.Path.Combine(snapshot, System.IO.Path.GetFileName(path))))
                {
                    continue;
                }

                string name = System.IO.Path.GetFileNameWithoutExtension(path);
                if (string.IsNullOrWhiteSpace(name))
                {
                    name = Regex.Replace(component.Name2.Split('/').Last(), @"-\d+$", "");
                }

                missing.Add(new StandardProduct
                {
                    Name = name,
                    Path = path,
                    Configuration = component.ReferencedConfiguration,
                    Quantity = 1,
                    Missing = true
                });
            }

            return GroupMissing(missing);
        }
    }
}
