using System;
using System.Linq;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed partial class DrawingEngine
    {
        private const double ShaftDetailMagnification = 2;
        private const double ShaftDetailMargin = 0.0015;
        private const double ShaftDetailDimensionGap = 0.0065;
        private const double MinimumDetailBaseline = 0.064;

        private void ShaftFlatDetail(Context main, FlatSection feature, string label, int index, int count)
        {
            var center = (double[])geometry.AxisOrigin.Clone();
            center[geometry.Axis] = feature.Station;
            double radius = geometry.Cylinders.Where(cylinder => cylinder.Direction == geometry.Axis && cylinder.Low <= feature.Station && cylinder.High >= feature.Station).Select(cylinder => cylinder.Radius).DefaultIfEmpty(feature.Width / 2).Max();
            radius = Math.Sqrt(radius * radius + feature.Length * feature.Length / 4) + ShaftDetailMargin;
            var at = Transform(center, main.Matrix);
            var sketch = (Sketch)main.View.GetSketch();
            var matrix = (double[])((MathTransform)sketch.ModelToSketchTransform).ArrayData;
            var local = Transform(at, matrix);
            drawing.ClearSelection2(true);
            sheetDocument.ActivateView(main.View.Name);
            main.View.FocusLocked = true;
            var boundary = ReferenceCircle(local[0], local[1], 0, radius * main.View.ScaleDecimal * Math.Abs(matrix[12]));
            boundary.ConstructionGeometry = false;
            boundary.Layer = "-None-";
            boundary.Select4(false, null);
            double y = sheetHeight * (count == 1 ? 0.36 : 0.44 - index * 0.18);
            var view = sheetDocument.CreateDetailViewAt3(sheetWidth * 0.78, y, 0, 0, ShaftDetailMagnification, 1, label, 1, true) as View;
            main.View.FocusLocked = false;
            sheetDocument.ActivateView("");
            if (view == null)
            {
                throw new InvalidOperationException("Cannot create an enlarged view of the short axial flat.");
            }
            view.RemoveAlignment();
            var context = new Context { View = view, LocalDetail = true };
            Refresh(context);
            foreach (Note note in view.GetNotes() as object[] ?? new object[0])
            {
                if (note.GetText().Contains("Масштаб"))
                {
                    var annotation = (Annotation)note.GetAnnotation();
                    annotation.SetPosition2(context.Bounds[2] + ShaftDetailMargin, (context.Bounds[1] + context.Bounds[3]) / 2 + TextHeight, 0);
                }
            }
            viewContexts.Add(context);
            result.Views++;
            var first = (double[])center.Clone();
            var last = (double[])center.Clone();
            first[geometry.Axis] -= feature.Length / 2;
            last[geometry.Axis] += feature.Length / 2;
            int axis = Math.Abs(context.Matrix[geometry.Axis * 3]) > Math.Abs(context.Matrix[geometry.Axis * 3 + 1]) ? 0 : 1;
            var a = Transform(first, context.Matrix);
            var b = Transform(last, context.Matrix);
            var labelPosition = axis == 0
                ? new[] { (a[0] + b[0]) / 2, Math.Max(MinimumDetailBaseline, context.Bounds[1] - ShaftDetailDimensionGap), 0 }
                : new[] { context.Bounds[2] + ShaftDetailDimensionGap, (a[1] + b[1]) / 2, 0 };
            Span(context, first, last, axis, axis == 0 ? "bottom" : "right", "axial-flat-length", 1, labelPosition);
        }
    }
}
