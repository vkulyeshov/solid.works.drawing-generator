using System;
using System.IO;
using System.Linq;
using SemanticDrawings;
using SolidWorks.Interop.sldworks;

public static class PropertyFixture
{
    public static int Run(string input, string output, string templates)
    {
        string originalHash = Runner.Hash(input);
        string fixture = Path.Combine(output, "Input", Path.GetFileName(input));
        Directory.CreateDirectory(Path.GetDirectoryName(fixture));
        File.Copy(input, fixture, true);
        File.SetAttributes(fixture, FileAttributes.Normal);
        using (var host = new NativeHost())
        {
            int error = 0, warning = 0;
            var model = host.Application.OpenDoc6(fixture, 1, 1, "", ref error, ref warning) as ModelDoc2;
            if (model == null)
            {
                throw new Exception("Cannot open the property fixture: " + error);
            }
            var properties = model.Extension.CustomPropertyManager[""];
            properties.Add3("MaterialSpecification", 30, "Сталь 40Х", 2);
            properties.Add3("TechnicalRequirements", 30, "Гострі крайки притупити 0,3×45°.", 2);
            properties.Add3("Hardness", 30, "Твердість 38–42 HRC.", 2);
            properties.Add3("ThreadCallout_M12", 30, "M12-7H", 2);
            properties.Add3("GeneralTolerances", 30, "Document tolerance statement must be overridden.", 2);
            string configuration = ((Configuration)model.ConfigurationManager.ActiveConfiguration).Name;
            const string tolerance = "Невказані граничні відхилення розмірів за ISO 2768-mK.";
            model.Extension.CustomPropertyManager[configuration].Add3("GeneralTolerances", 30, tolerance, 2);
            if (!model.Save3(1, ref error, ref warning))
            {
                throw new Exception("Cannot save the property fixture: " + error);
            }
            host.Application.CloseDoc(model.GetTitle());
        }
        string generated = Path.Combine(output, "Generated");
        int status = Runner.Run(fixture, generated, templates, "auto", "", true, false, false, 300);
        if (status != 0)
        {
            throw new Exception("Property fixture generation failed.");
        }
        var json = new System.Web.Script.Serialization.JavaScriptSerializer();
        var state = json.Deserialize<RunState>(File.ReadAllText(Path.Combine(generated, "generation-state.json")));
        var result = state.Jobs.Values.Single(job => job.Status == "DONE").Result;
        if (result.TechnicalRequirements.Count != 3 || !json.Serialize(result.Measurements).Contains("M12-7H")
            || result.TechnicalRequirements.Contains(ManufacturingData.DefaultGeneralTolerances)
            || !result.TechnicalRequirements.Contains("Невказані граничні відхилення розмірів за ISO 2768-mK."))
        {
            throw new Exception("Model properties were not transferred into drawing annotations.");
        }
        if (DrawingAudit.Run(generated) != 0 || Runner.Hash(input) != originalHash)
        {
            throw new Exception("Saved fixture validation or original source integrity failed.");
        }
        Console.WriteLine("PASS native model properties, thread class, technical requirements and unchanged original.");
        return 0;
    }
}
