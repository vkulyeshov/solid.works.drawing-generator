using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class AssemblyInspection
    {
        private const int ReadOnlyOpen = 2;
        public static void Run(string input, string output)
        {
            Directory.CreateDirectory(output);
            string models = Path.Combine(output, "Models");
            Directory.CreateDirectory(models);
            var sources = Directory.GetFiles(Path.GetDirectoryName(input)).Where(path => !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal) && (Path.GetExtension(path).Equals(".sldasm", StringComparison.OrdinalIgnoreCase) || Path.GetExtension(path).Equals(".sldprt", StringComparison.OrdinalIgnoreCase))).ToArray();
            var hashes = sources.ToDictionary(path => path, Runner.Hash);
            foreach (string source in sources)
            {
                string copy = Path.Combine(models, Path.GetFileName(source));
                File.Copy(source, copy, true);
                File.SetAttributes(copy, FileAttributes.Normal);
            }

            var report = new List<object>();
            using (var host = new NativeHost())
            {
                using (var timeout = new Timer(ignored => host.Abort(), null, 120000, Timeout.Infinite))
                {
                    ReferenceInspection.Remap(host.Application, models, Path.Combine(output, "inspection.log"));
                    int error = 0, warning = 0;
                    var model = host.Application.OpenDoc6(Path.Combine(models, Path.GetFileName(input)), SwApi.AssemblyDocument, SwApi.OpenSilent | ReadOnlyOpen, "", ref error, ref warning) as ModelDoc2;
                    if (model == null)
                    {
                        throw new InvalidOperationException("Cannot inspect assembly: " + error);
                    }

                    var components = ((AssemblyDoc)model).GetComponents(false) as object[];
                    var geometry = Geometry.Read(model);
                    File.WriteAllText(Path.Combine(output, "break-faces.json"), new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(new { geometry.Bounds, geometry.BreakGeometryVerified, geometry.BreakFaces }), Encoding.UTF8);
                    foreach (Component2 component in components ?? new object[0])
                    {
                        string path = component.GetPathName();
                        object bodyInfo;
                        var bodies = component.GetBodies3(0, out bodyInfo) as Array;
                        var triangles = component.GetTessTriangles(false) as Array;
                        bool missing = !component.IsVirtual && !File.Exists(Path.Combine(models, Path.GetFileName(path)));
                        int bodyCount = bodies == null ? 0 : bodies.Length;
                        int triangleValues = triangles == null ? 0 : triangles.Length;
                        bool loaded = component.GetModelDoc2() != null;
                        report.Add(new { name = component.Name2, path = path, missing = missing, suppression = component.GetSuppression2(), hidden = component.IsHidden(false), modelLoaded = loaded, bodies = bodyCount, triangleValues = triangleValues });
                        if (missing)
                        {
                            Console.WriteLine("MISSING " + component.Name2 + "; suppressed=" + component.IsSuppressed() + "; model=" + loaded + "; bodies=" + bodyCount + "; triangleValues=" + triangleValues);
                        }
                    }

                    host.Application.CloseAllDocuments(true);
                }
            }

            foreach (var source in hashes)
            {
                if (Runner.Hash(source.Key) != source.Value)
                {
                    throw new InvalidOperationException("Source changed during inspection: " + source.Key);
                }
            }

            var json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            File.WriteAllText(Path.Combine(output, "assembly-components.json"), json.Serialize(report), Encoding.UTF8);
        }
    }
}
