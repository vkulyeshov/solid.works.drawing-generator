using System;
using System.IO;
using System.Linq;
using SemanticDrawings;
using SolidWorks.Interop.sldworks;

public static class NativeBreakFixture
{
    private const int DefaultPartTemplate = 8;
    private const int CheckImportedBody = 1;
    private const double Length = 1.200;
    private const double Width = 0.020;
    private const double Thickness = 0.004;

    public static string Create(string folder)
    {
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "90.000_LongBlank.SLDPRT");
        using (var host = new NativeHost())
        {
            string template = host.Application.GetUserPreferenceStringValue(DefaultPartTemplate);
            if (!File.Exists(template))
            {
                string installed = Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.CommonApplicationData), "SOLIDWORKS");
                template = Directory.Exists(installed) ? Directory.EnumerateFiles(installed, "*.prtdot", SearchOption.AllDirectories)
                    .Where(file => string.Equals(Path.GetFileName(Path.GetDirectoryName(file)), "templates", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(file => file).FirstOrDefault() : null;
            }
            if (string.IsNullOrEmpty(template))
            {
                throw new FileNotFoundException("No installed part template is available for the native fixture.");
            }
            var model = host.Application.NewDocument(template, 0, 0, 0) as ModelDoc2;
            if (model == null)
            {
                throw new InvalidOperationException("Cannot create the long-bar fixture from the installed part template.");
            }
            var body = ((Modeler)host.Application.GetModeler()).CreateBodyFromBox3(
                new[] { 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, Length, Width, Thickness });
            if (body == null || ((PartDoc)model).CreateFeatureFromBody3(body, false, CheckImportedBody) == null)
            {
                throw new InvalidOperationException("Cannot create the constant-section test body.");
            }
            int error = 0, warning = 0;
            if (!model.Extension.SaveAs(path, SwApi.SaveCurrentVersion, SwApi.SaveSilent, null, ref error, ref warning))
            {
                throw new InvalidOperationException("Cannot save the test-owned part: " + error);
            }
            host.Application.CloseDoc(model.GetTitle());
        }
        return path;
    }
}
