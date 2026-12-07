using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private void ThreadCallout(Context context, ThreadSpecification thread, int count, double[] attachment)
        {
            if (!covered.Add("thread|" + thread.Caption))
            {
                return;
            }
            if (attachment == null)
            {
                // Choose a radial direction in the view plane, rather than putting the arrow at the hole centre.
                var radial = Enumerable.Range(0, 3).Select(axis => context.Matrix[axis * 3 + 1]).ToArray();
                double projection = radial.Zip(thread.Axis, (a, b) => a * b).Sum();
                radial = radial.Select((value, axis) => value - projection * thread.Axis[axis]).ToArray();
                double length = Math.Sqrt(radial.Sum(value => value * value));
                if (length < Geometry.ToleranceMetres)
                {
                    radial = Enumerable.Range(0, 3).Select(axis => context.Matrix[axis * 3]).ToArray();
                    length = Math.Sqrt(radial.Sum(value => value * value));
                }
                attachment = thread.Center.Select((value, axis) => value + thread.Radius * radial[axis] / length).ToArray();
            }
            string caption = (count > 1 ? count + "× " : "") + thread.Caption;
            LeaderCallout(context, attachment, "right", caption);
            result.Dimensions++;
            result.Measurements.Add(new { role = "thread", valueMm = thread.NominalDiameterMm, valueDegrees = 0, unit = "mm", count = count, reference = "native-cosmetic-thread", noteText = caption });
        }

        private void AddThreadAnnotations()
        {
            if (manufacturing.Threads.Count == 0)
            {
                return;
            }
            ActivateDrawing();
            drawing.SetUserPreferenceToggle(SwApi.DisplayCosmeticThreads, true);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView("");
            // Import only native cosmetic-thread graphics. Keep the generator's bounded callout layout.
            sheetDocument.InsertModelAnnotations3(SwApi.ImportEntireModel, SwApi.InsertCosmeticThreads, true, false, false, false);
            drawing.ForceRebuild3(false);
            foreach (var context in viewContexts)
            {
                if (context.View.GetCThreadCount() > 0)
                {
                    result.CosmeticThreadViews.Add(context.View.Name);
                }
                foreach (var cosmetic in (context.View.GetCThreads() as object[] ?? new object[0]).OfType<CThread>())
                {
                    var automaticCallout = cosmetic.ThreadCallout;
                    if (automaticCallout != null)
                    {
                        ((Annotation)automaticCallout.GetAnnotation()).Visible = SwApi.HiddenAnnotation;
                    }
                }
            }
            foreach (var group in manufacturing.Threads.GroupBy(thread => thread.Caption))
            {
                var thread = group.First();
                if (covered.Contains("thread|" + thread.Caption))
                {
                    continue;
                }
                var context = viewContexts.Where(view => !view.LocalDetail)
                    .OrderByDescending(view => Math.Abs(Enumerable.Range(0, 3).Sum(axis => thread.Axis[axis] * view.Matrix[axis * 3 + 2])))
                    .First();
                ThreadCallout(context, thread, group.Count(), null);
            }
            log("THREAD native feature callouts=" + manufacturing.Threads.Select(thread => thread.Caption).Distinct().Count() + "; graphic views=" + result.CosmeticThreadViews.Count);
            if (result.CosmeticThreadViews.Count == 0)
            {
                Warning("Native cosmetic thread graphics were not available in the selected views; feature callouts were retained.");
            }
        }
    }
}
