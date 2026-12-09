using System;
using System.Collections.Generic;
using System.Threading;
using SemanticDrawings;
using SolidWorks.Interop.sldworks;

public static class NativePdfFixture
{
    private const int A4Paper = 7;
    private const int NoTemplate = 13;
    private const int ReadOnlyOpen = 2;
    private const int FixtureTimeoutMilliseconds = 120000;
    private const int SingleZone = 1;
    private const double A4Width = 0.210;
    private const double A4Height = 0.297;

    public static Dictionary<string, int> Prepare(string part, string multiSheetPart, string assembly)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        using (var host = new NativeHost())
        using (var timeout = new Timer(ignored => host.Abort(), null, FixtureTimeoutMilliseconds, Timeout.Infinite))
        {
            foreach (string path in new[] { multiSheetPart, part, assembly })
            {
                int error = 0, warning = 0;
                bool addSheet = path == multiSheetPart;
                var model = host.Application.OpenDoc6(path, SwApi.DrawingDocument, SwApi.OpenSilent | (addSheet ? 0 : ReadOnlyOpen), "", ref error, ref warning) as ModelDoc2;
                if (model == null)
                {
                    throw new InvalidOperationException("Cannot open test-owned drawing: " + error);
                }
                var drawing = (DrawingDoc)model;
                if (addSheet)
                {
                    string originalSheet = ((string[])drawing.GetSheetNames())[0];
                    model.Visible = true;
                    host.Application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
                    if (!drawing.NewSheet4("PDF export test", A4Paper, NoTemplate, 1, 1, true, "", A4Width, A4Height, "", 0, 0, 0, 0, SingleZone, SingleZone))
                    {
                        throw new InvalidOperationException("Cannot add a second sheet to the test-owned drawing.");
                    }
                    var note = model.InsertNote("Перевірка експорту другого аркуша") as Note;
                    ((Annotation)note.GetAnnotation()).SetPosition2(A4Width / 4, A4Height / 2, 0);
                    drawing.ActivateSheet(originalSheet);
                    if (!model.Extension.SaveAs(path, SwApi.SaveCurrentVersion, SwApi.SaveSilent, null, ref error, ref warning))
                    {
                        throw new InvalidOperationException("Cannot save the test-owned multi-sheet drawing: " + error);
                    }
                }
                counts.Add(path, ((string[])drawing.GetSheetNames()).Length);
                host.Application.CloseAllDocuments(true);
            }
        }
        return counts;
    }
}
