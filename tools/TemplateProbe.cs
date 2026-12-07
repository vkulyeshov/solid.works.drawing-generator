using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class TemplateProbe
    {
        public static void Run(string folder, string output)
        {
            Directory.CreateDirectory(output);
            var report = new List<object>();
            using (var host = new NativeHost())
            {
                foreach (var spec in SheetPlan.Formats)
                {
                    foreach (bool explicitPaper in new[]
                    {
                        false,
                        true
                    }

                    )
                    {
                        int paper = spec.Name == "A4" ? 7 : spec.Name == "A3" ? 8 : spec.Name == "A2" ? 9 : 10;
                        var doc = (ModelDoc2)host.Application.NewDocument(Path.Combine(folder, spec.Template), explicitPaper ? paper : 0, explicitPaper ? spec.Width : 0, explicitPaper ? spec.Height : 0);
                        try
                        {
                            var drawing = (DrawingDoc)doc;
                            var sheet = (Sheet)drawing.GetCurrentSheet();
                            var view = (View)drawing.GetFirstView();
                            var notes = view.GetNotes() as object[];
                            var text = notes == null ? new string[0] : notes.Cast<Note>().Select(note => note.GetName() + ": " + note.GetText()).ToArray();
                            report.Add(new { Paper = spec.Name, Explicit = explicitPaper, Format = sheet.GetTemplateName(), Properties = sheet.GetProperties(), Notes = text });
                            Console.WriteLine(spec.Name + " explicit=" + explicitPaper + " notes=" + text.Length + " format=" + sheet.GetTemplateName());
                            int error = 0, warning = 0;
                            doc.Extension.SaveAs(Path.Combine(output, spec.Name + "-" + explicitPaper + ".pdf"), 0, 1, null, ref error, ref warning);
                        }
                        finally
                        {
                            host.Application.CloseDoc(doc.GetTitle());
                        }
                    }
                }
            }

            File.WriteAllText(Path.Combine(output, "templates.json"), new JavaScriptSerializer().Serialize(report), Encoding.UTF8);
        }
    }
}
