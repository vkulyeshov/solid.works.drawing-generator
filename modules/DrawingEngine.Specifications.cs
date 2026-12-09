using System;
using System.Collections.Generic;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private const double RequirementLinePitch = 0.0055;
        private const double RequirementGap = 0.004;

        private void AddTechnicalRequirements()
        {
            if (manufacturing.Requirements.Count == 0)
            {
                log("SPEC no manufacturing requirements supplied in model properties; none inferred from geometry");
                return;
            }
            var occupied = viewContexts.Select(context => context.Bounds).ToList();
            occupied.AddRange(sheetObstacles);
            foreach (var context in viewContexts)
            {
                for (var display = context.View.GetFirstDisplayDimension5() as DisplayDimension; display != null; display = display.GetNext5() as DisplayDimension)
                {
                    occupied.AddRange(NativeLayout.TextEnvelopes(display));
                }
            }
            var featureNotes = layoutNotes.Concat(viewContexts.SelectMany(context => (context.View.GetNotes() as object[] ?? new object[0]).OfType<Note>())).Distinct()
                .Where(note => ((Annotation)note.GetAnnotation()).Visible != SwApi.HiddenAnnotation).ToArray();
            occupied.AddRange(featureNotes.SelectMany(NativeLayout.NoteTextEnvelopes));
            occupied.AddRange(featureNotes.SelectMany(NativeLayout.NoteLeaderEnvelopes));
            foreach (double width in new[] { Math.Min(0.170, sheetWidth - 0.040), 0.120, 0.090 })
            {
                int characters = (int)(width / (TextHeight * 0.60));
                var lines = new List<string>();
                for (int index = 0; index < manufacturing.Requirements.Count; index++)
                {
                    string text = (index + 1) + ". " + manufacturing.Requirements[index].Replace("\\n", "\n");
                    foreach (string paragraph in text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string remaining = paragraph;
                        while (remaining.Length > characters)
                        {
                            int end = remaining.LastIndexOf(' ', characters);
                            if (end <= 0)
                            {
                                end = characters;
                            }
                            lines.Add(remaining.Substring(0, end));
                            remaining = remaining.Substring(end).TrimStart();
                        }
                        lines.Add(remaining);
                    }
                }
                double height = lines.Count * RequirementLinePitch;
                var free = SheetPlan.FindFreeBlock(sheetWidth, sheetHeight, width, height, occupied, RequirementGap);
                if (free == null)
                {
                    continue;
                }
                drawing.ClearSelection2(true);
                sheetDocument.ActivateView("");
                var note = (Note)drawing.InsertNote(string.Join("\n", lines));
                var annotation = (Annotation)note.GetAnnotation();
                StyleDimensionAnnotation(annotation);
                var format = (TextFormat)annotation.GetTextFormat(0);
                format.CharHeight = TextHeight;
                format.TypeFaceName = "GOST Type BU";
                annotation.SetTextFormat(0, false, format);
                annotation.SetPosition2(free[0], free[3], 0);
                layoutNotes.Add(note);
                result.TechnicalRequirements.AddRange(manufacturing.Requirements);
                result.RequirementLayoutVersion = 1;
                log("SPEC technical requirements placed in free sheet area; lines=" + lines.Count);
                return;
            }
            throw new SheetCapacityException("Model technical requirements do not fit the free sheet area.");
        }
    }
}
