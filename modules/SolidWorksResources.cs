using System;
using System.IO;

namespace SemanticDrawings
{
    public static class SolidWorksResources
    {
        private const string LanguageDirectory = "lang";
        private const string BomLanguage = "english";
        private const string StandardBomTemplate = "bom-standard.sldbomtbt";

        public static string BomTemplatePath(string executablePath)
        {
            if (string.IsNullOrWhiteSpace(executablePath))
            {
                throw new ArgumentException("SolidWorks did not return its installation path.");
            }
            string installation = executablePath.Trim().Trim('"').TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (Path.GetExtension(installation).Equals(".exe", StringComparison.OrdinalIgnoreCase))
            {
                installation = Path.GetDirectoryName(installation);
            }
            // GetExecutablePath is supplied by the running CAD application.
            // The interop assembly can live in a copied launcher cache instead.
            return Path.GetFullPath(Path.Combine(installation, LanguageDirectory, BomLanguage, StandardBomTemplate));
        }

        public static string RequireBomTemplate(string executablePath)
        {
            string template = BomTemplatePath(executablePath);
            if (!File.Exists(template))
            {
                throw new FileNotFoundException("The installed SolidWorks standard BOM template was not found: " + template, template);
            }
            return template;
        }
    }
}
