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
    public static class ModelInspection
    {
        public static void Run(string input, string output, string filter = "")
        {
            var report = new List<object>();
            var json = new JavaScriptSerializer
            {
                MaxJsonLength = int.MaxValue
            };
            using (var host = new NativeHost())
            {
                host.Application.SetCurrentWorkingDirectory(input);
                foreach (string file in Directory.GetFiles(input, "*.sldprt").Where(path => !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal) && (filter.Length == 0 || filter.Split(',').Any(item => Path.GetFileName(path).IndexOf(item, StringComparison.OrdinalIgnoreCase) >= 0))).OrderBy(path => new FileInfo(path).Length))
                {
                    Console.WriteLine("Analyzing " + Path.GetFileName(file));
                    ModelDoc2 doc = null;
                    try
                    {
                        int error = 0, warning = 0;
                        doc = host.Application.OpenDoc6(file, 1, 3, "", ref error, ref warning) as ModelDoc2;
                        if (doc == null)
                        {
                            throw new InvalidOperationException("Cannot open model: " + error);
                        }

                        Console.WriteLine("Opened " + doc.GetTitle());
                        doc.Visible = true;
                        host.Application.ActivateDoc3(doc.GetTitle(), false, 0, ref error);
                        var geometry = Geometry.Read(doc);
                        Console.WriteLine("Read geometry: " + geometry.Family + "; bounds=" + string.Join(",", geometry.Bounds));
                        // Preserve the useful geometry even if a later feature COM call fails.
                        report.Add(geometry);
                        File.WriteAllText(output, json.Serialize(report), Encoding.UTF8);
                        var feature = doc.FirstFeature() as Feature;
                        var seen = new HashSet<string>();
                        var seenFeatures = new HashSet<string>();
                        while (feature != null && seenFeatures.Add(feature.Name))
                        {
                            var display = feature.GetFirstDisplayDimension() as DisplayDimension;
                            while (display != null)
                            {
                                var dimension = display.GetDimension2(0) as Dimension;
                                if (dimension != null && !seen.Add(dimension.FullName))
                                {
                                    break;
                                }
                                if (dimension != null)
                                {
                                    geometry.FeatureDimensions.Add(new ModelDimensionInfo { Feature = feature.Name, FeatureType = feature.GetTypeName2(), Name = dimension.FullName, Type = display.Type2, Value = dimension.SystemValue });
                                }

                                display = feature.GetNextDisplayDimension(display) as DisplayDimension;
                            }

                            feature = feature.GetNextFeature() as Feature;
                        }

                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine(ex.ToString());
                        report.Add(new { Path = file, Error = ex.ToString() });
                    }
                    finally
                    {
                        if (doc != null)
                        {
                            host.Application.CloseDoc(doc.GetTitle());
                        }
                    }

                    File.WriteAllText(output, json.Serialize(report), Encoding.UTF8);
                }
            }
        }
    }
}
