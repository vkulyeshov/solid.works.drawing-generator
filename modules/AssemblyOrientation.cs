using System;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class AssemblyOrientation
    {
        private const string IsometricName = "SG_Isometric";
        private const double DirectionTolerance = 0.000001;

        public static bool IsUpright(double[] matrix, int upAxis, int upSign)
        {
            return matrix != null && matrix.Length >= 9 && upAxis >= 0 && upAxis < 3 && Math.Abs(upSign) == 1
                && matrix[upAxis * 3 + 1] * upSign > DirectionTolerance
                && matrix[upAxis * 3 + 2] * upSign > DirectionTolerance;
        }

        public static View CreateIsometric(SldWorks application, ModelDoc2 drawing, DrawingDoc document, ModelDoc2 model, bool reversedUp, double x, double y)
        {
            int error = 0;
            application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
            model.ShowNamedView2("", SwApi.IsometricView);
            var camera = (ModelView)model.ActiveView;
            var standard = (double[])((MathTransform)camera.Orientation3).ArrayData;
            int desired = reversedUp ? -1 : 1;
            for (int candidate = 0; candidate < (reversedUp ? 2 : 1); candidate++)
            {
                var orientation = (double[])standard.Clone();
                if (reversedUp)
                {
                    foreach (int index in candidate == 0 ? new[] { 3, 4, 5, 6, 7, 8 } : new[] { 1, 2, 4, 5, 7, 8 })
                    {
                        orientation[index] = -orientation[index];
                    }
                }
                application.ActivateDoc3(model.GetTitle(), false, 0, ref error);
                camera.Orientation3 = (MathTransform)((MathUtility)application.GetMathUtility()).CreateTransform(orientation);
                model.GraphicsRedraw2();
                model.DeleteNamedView(IsometricName);
                model.NameView(IsometricName);
                int warning = 0;
                if (!model.Save3(SwApi.SaveSilent, ref error, ref warning))
                {
                    throw new InvalidOperationException("Cannot save the owned assembly camera: " + error);
                }
                application.ActivateDoc3(drawing.GetTitle(), false, 0, ref error);
                var view = document.CreateDrawViewFromModelView3(model.GetPathName(), IsometricName, x, y, 0) as View;
                if (view == null)
                {
                    throw new InvalidOperationException("Cannot create the assembly isometric view.");
                }
                var matrix = (double[])((MathTransform)view.ModelToViewTransform).ArrayData;
                if (matrix[5] * desired > DirectionTolerance)
                {
                    if (matrix[4] * desired < 0)
                    {
                        view.Angle += Math.PI;
                    }
                    return view;
                }
                drawing.ClearSelection2(true);
                drawing.Extension.SelectByID2(view.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);
                drawing.EditDelete();
            }
            throw new InvalidOperationException("The native assembly camera does not face the upright side.");
        }
    }
}
