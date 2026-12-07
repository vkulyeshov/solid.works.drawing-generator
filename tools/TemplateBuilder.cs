// Native form-1 geometry shared with the established DSTU template builder.
using System;
using System.IO;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public static class TemplateBuilder
    {
        const string Font = "GOST Type BU";
        class Spec
        {
            public string Name, Format;
            public double W, H, CW, CH;
            public bool Rotate, PortraitA3;
            public int Paper;
            public Spec(string name, string fmt, double w, double h, bool rotate, bool portrait, int paper)
            {
                Name = name;
                Format = fmt;
                W = w;
                H = h;
                Rotate = rotate;
                PortraitA3 = portrait;
                Paper = paper;
                CW = rotate ? h : w;
                CH = rotate ? w : h;
            }
        }

        class Cell
        {
            public string Name, Text;
            public double X, Y, W, H, Size, Angle;
            public Cell(string name, string text, double x, double y, double w, double h, double size, double angle)
            {
                Name = name;
                Text = text;
                X = x;
                Y = y;
                W = w;
                H = h;
                Size = size;
                Angle = angle;
            }
        }

        static readonly Spec[] Specs =
        {
            new Spec("A2.landscape", "A2", 594, 420, false, false, 9),
            new Spec("A1.landscape", "A1", 841, 594, false, false, 10)
        };
        static readonly string[] Properties =
        {
            "Designation",
            "Description",
            "Material",
            "Mass",
            "Liter1",
            "Liter2",
            "Liter3",
            "Organization",
            "SheetNumber",
            "DrawnBy",
            "DrawnDate",
            "CheckedBy",
            "CheckedDate",
            "TechnicalControlBy",
            "TechnicalControlDate",
            "NormControlBy",
            "NormControlDate",
            "ApprovedBy",
            "ApprovedDate",
            "InventoryOriginal",
            "OriginalAcceptance",
            "InventoryReplacement",
            "InventoryDuplicate",
            "DuplicateAcceptance",
            "ReferenceDesignation",
            "FirstUse",
            "CopiedBy"
        };
        static string Link(string name)
        {
            return "$PRP:\"" + name + "\"";
        }

        static double UpperAuxHeight(Spec s)
        {
            return s.CH < 270 ? 50 : 120;
        }

        static double[] Point(Spec s, double x, double y)
        {
            return s.Rotate ? new[]
            {
                (s.CH - y) / 1000,
                x / 1000,
                0
            }

            : new[]
            {
                x / 1000,
                y / 1000,
                0
            };
        }

        static void Line(ModelDoc2 d, Spec s, string layer, double x1, double y1, double x2, double y2)
        {
            double[] a = Point(s, x1, y1), b = Point(s, x2, y2);
            SketchSegment seg = (SketchSegment)d.SketchManager.CreateLine(a[0], a[1], 0, b[0], b[1], 0);
            if (seg == null)
            {
                throw new Exception("Cannot create format line");
            }

            seg.Layer = layer;
            seg.LayerOverride = 0;
        }

        static void Rect(ModelDoc2 d, Spec s, string layer, double x, double y, double w, double h)
        {
            Line(d, s, layer, x, y, x + w, y);
            Line(d, s, layer, x + w, y, x + w, y + h);
            Line(d, s, layer, x + w, y + h, x, y + h);
            Line(d, s, layer, x, y + h, x, y);
        }

        static void DrawGeometry(ModelDoc2 d, Spec s)
        {
            string main = "DSTU_MAIN", thin = "DSTU_THIN";
            double x = s.CW - 190, y = 5;
            SketchManager sm = d.SketchManager;
            sm.AddToDB = true;
            try
            {
                Rect(d, s, main, 20, 5, s.CW - 25, s.CH - 10);
                // Main inscription: 185 x 55. Its bottom/right edges coincide with the frame.
                Line(d, s, main, x, y, x, y + 55);
                Line(d, s, main, x, y + 55, x + 185, y + 55);
                Line(d, s, main, x + 65, y, x + 65, y + 55);
                Line(d, s, main, x + 65, y + 40, x + 185, y + 40);
                Line(d, s, main, x + 65, y + 15, x + 185, y + 15);
                Line(d, s, main, x + 135, y, x + 135, y + 40);
                foreach (double xx in new[]
                {
                    17.0,
                    40.0,
                    55.0
                }

                )
                {
                    Line(d, s, thin, x + xx, y, x + xx, y + 55);
                }

                Line(d, s, thin, x + 7, y + 30, x + 7, y + 55);
                for (int yy = 5; yy < 55; yy += 5)
                {
                    Line(d, s, thin, x, y + yy, x + 65, y + yy);
                }

                Line(d, s, thin, x + 135, y + 35, x + 185, y + 35);
                Line(d, s, thin, x + 135, y + 20, x + 185, y + 20);
                foreach (double xx in new[]
                {
                    150.0,
                    167.0
                }

                )
                {
                    Line(d, s, thin, x + xx, y + 20, x + xx, y + 40);
                }

                foreach (double xx in new[]
                {
                    140.0,
                    145.0
                }

                )
                {
                    Line(d, s, thin, x + xx, y + 20, x + xx, y + 35);
                }

                Line(d, s, thin, x + 155, y + 15, x + 155, y + 20);
                // Graph 26: 70 x 14, rotated per clause 6.1 and appendix A.
                if (s.PortraitA3)
                {
                    Line(d, s, main, s.CW - 19, s.CH - 75, s.CW - 19, s.CH - 5);
                    Line(d, s, main, s.CW - 19, s.CH - 75, s.CW - 5, s.CH - 75);
                }
                else
                {
                    Line(d, s, main, 20, s.CH - 19, 90, s.CH - 19);
                    Line(d, s, main, 90, s.CH - 19, 90, s.CH - 5);
                }

                // Additional inventory/acceptance columns 19-25, matching form 1 and reference.
                Rect(d, s, main, 8, 5, 12, 145);
                Line(d, s, thin, 13, 5, 13, 150);
                foreach (double yy in new[]
                {
                    30.0,
                    65.0,
                    90.0,
                    115.0
                }

                )
                {
                    Line(d, s, thin, 8, yy, 20, yy);
                }

                double ah = UpperAuxHeight(s);
                Rect(d, s, main, 8, s.CH - 5 - ah, 12, ah);
                Line(d, s, thin, 13, s.CH - 5 - ah, 13, s.CH - 5);
                Line(d, s, thin, 8, s.CH - 5 - ah / 2, 20, s.CH - 5 - ah / 2);
            }
            finally
            {
                sm.AddToDB = false;
            }
        }

        static List<Cell> Cells(Spec s)
        {
            var c = new List<Cell>();
            double x = s.CW - 190, y = 5;
            c.Add(new Cell("Designation", Link("Designation"), x + 65, y + 40, 120, 15, 5, 0));
            c.Add(new Cell("Description", Link("Description"), x + 65, y + 15, 70, 25, 5, 0));
            c.Add(new Cell("Material", Link("Material"), x + 65, y, 70, 15, 3.5, 0));
            c.Add(new Cell("Organization", Link("Organization"), x + 135, y, 50, 15, 3.5, 0));
            string[] heads =
            {
                "Літ.",
                "Маса",
                "Масштаб"
            };
            double[] starts =
            {
                135,
                150,
                167
            }, widths =
            {
                15,
                17,
                18
            };
            for (int i = 0; i < 3; i++)
            {
                c.Add(new Cell("Header_" + i, heads[i], x + starts[i], y + 35, widths[i], 5, 2.5, 0));
            }

            for (int i = 0; i < 3; i++)
            {
                c.Add(new Cell("Liter" + (i + 1), Link("Liter" + (i + 1)), x + 135 + 5 * i, y + 20, 5, 15, 3.5, 0));
            }

            c.Add(new Cell("Mass", Link("Mass"), x + 150, y + 20, 17, 15, 3.5, 0));
            c.Add(new Cell("Scale", Link("SW-Sheet Scale"), x + 167, y + 20, 18, 15, 3.5, 0));
            c.Add(new Cell("SheetNumber", "Аркуш " + Link("SheetNumber"), x + 135, y + 15, 20, 5, 2.5, 0));
            c.Add(new Cell("SheetCount", "Аркушів " + Link("SW-Total Sheets"), x + 155, y + 15, 30, 5, 2.5, 0));
            string[] rh =
            {
                "Зм.",
                "Аркуш",
                "№ докум.",
                "Підп.",
                "Дата"
            };
            double[] rs =
            {
                0,
                7,
                17,
                40,
                55
            }, rw =
            {
                7,
                10,
                23,
                15,
                10
            };
            for (int i = 0; i < 5; i++)
            {
                c.Add(new Cell("RevisionHeader_" + i, rh[i], x + rs[i], y + 30, rw[i], 5, 2.5, 0));
            }

            string[] roles =
            {
                "Затв.",
                "Н. контр.",
                "",
                "Т. контр.",
                "Перев.",
                "Розроб."
            };
            string[] names =
            {
                "ApprovedBy",
                "NormControlBy",
                "",
                "TechnicalControlBy",
                "CheckedBy",
                "DrawnBy"
            };
            string[] dates =
            {
                "ApprovedDate",
                "NormControlDate",
                "",
                "TechnicalControlDate",
                "CheckedDate",
                "DrawnDate"
            };
            for (int i = 0; i < 6; i++)
            {
                if (roles[i] == "")
                {
                    continue;
                }

                c.Add(new Cell("Role_" + i, roles[i], x, y + 5 * i, 17, 5, 2.5, 0));
                c.Add(new Cell(names[i], Link(names[i]), x + 17, y + 5 * i, 23, 5, 2.5, 0));
                c.Add(new Cell(dates[i], Link(dates[i]), x + 55, y + 5 * i, 10, 5, 2.5, 0));
            }

            if (s.PortraitA3)
            {
                c.Add(new Cell("Designation26", Link("Designation"), s.CW - 19, s.CH - 75, 14, 70, 5, 90));
            }
            else
            {
                c.Add(new Cell("Designation26", Link("Designation"), 20, s.CH - 19, 70, 14, 5, 180));
            }

            string[] inv =
            {
                "Інв. № ориг.",
                "Підп. та дата",
                "Зам. інв. №",
                "Інв. № дубл.",
                "Підп. та дата"
            };
            string[] ip =
            {
                "InventoryOriginal",
                "OriginalAcceptance",
                "InventoryReplacement",
                "InventoryDuplicate",
                "DuplicateAcceptance"
            };
            double[] iy =
            {
                5,
                30,
                65,
                90,
                115
            }, ih =
            {
                25,
                35,
                25,
                25,
                35
            };
            for (int i = 0; i < 5; i++)
            {
                c.Add(new Cell("InventoryLabel_" + i, inv[i], 8, iy[i], 5, ih[i], 2.5, 90));
                c.Add(new Cell(ip[i], Link(ip[i]), 13, iy[i], 7, ih[i], 2.5, 90));
            }

            double ah = UpperAuxHeight(s), half = ah / 2;
            c.Add(new Cell("ReferenceLabel", "Довід. №", 8, s.CH - 5 - ah, 5, half, 2.5, 90));
            c.Add(new Cell("ReferenceDesignation", Link("ReferenceDesignation"), 13, s.CH - 5 - ah, 7, half, 3.5, 90));
            c.Add(new Cell("FirstUseLabel", "Перв. застос.", 8, s.CH - 5 - half, 5, half, 2.5, 90));
            c.Add(new Cell("FirstUse", Link("FirstUse"), 13, s.CH - 5 - half, 7, half, 3.5, 90));
            c.Add(new Cell("CopiedBy", "Копіював " + Link("CopiedBy"), x + 65, 0, 70, 5, 2.5, 0));
            c.Add(new Cell("Format", "Формат " + s.Format, x + 135, 0, 50, 5, 2.5, 0));
            return c;
        }

        static Note AddCell(ModelDoc2 d, Spec s, Cell cell)
        {
            d.ClearSelection2(true);
            Note n = (Note)d.InsertNote(cell.Text);
            if (n == null)
            {
                throw new Exception("Cannot insert " + cell.Name);
            }

            n.SetName("DSTU_" + cell.Name);
            Annotation a = (Annotation)n.GetAnnotation();
            a.Layer = "DSTU_TEXT";
            TextFormat tf = (TextFormat)a.GetTextFormat(0);
            tf.TypeFaceName = Font;
            tf.CharHeight = cell.Size / 1000;
            tf.Italic = true;
            tf.Bold = false;
            tf.WidthFactor = 1;
            // Eight-character DD.MM.YY dates must fit the 10 mm form-1 date column.
            if (cell.Name.EndsWith("Date"))
            {
                tf.WidthFactor = .8;
            }

            if (!a.SetTextFormat(0, false, tf))
            {
                throw new Exception("Cannot format " + cell.Name);
            }

            n.SetTextJustification(2);
            n.SetTextVerticalJustification(1);
            n.Angle = (cell.Angle + (s.Rotate ? 90 : 0)) * Math.PI / 180;
            double[] p = Point(s, cell.X + cell.W / 2, cell.Y + cell.H / 2);
            a.SetPosition2(p[0], p[1], 0);
            return n;
        }

        static void Save(ModelDoc2 d, string path)
        {
            int error = 0, warning = 0;
            if (!d.Extension.SaveAs(path, 0, 1, null, ref error, ref warning))
            {
                throw new Exception("Save failed " + path + ": " + error);
            }
        }

        static void Configure(ModelDoc2 d)
        {
            d.Extension.SetUserPreferenceInteger(13, 0, 6);
            d.Extension.SetUserPreferenceInteger(263, 0, 0);
            d.Extension.SetUserPreferenceInteger(47, 0, 0);
            d.Extension.SetUserPreferenceInteger(24, 0, 2);
            d.Extension.SetUserPreferenceInteger(28, 0, 1);
            foreach (int i in new[]
            {
                0,
                1
            }

            )
            {
                TextFormat tf = (TextFormat)d.GetUserPreferenceTextFormat(i);
                tf.TypeFaceName = Font;
                tf.CharHeight = .0035;
                tf.Italic = true;
                d.SetUserPreferenceTextFormat(i, tf);
            }

            LayerMgr layers = (LayerMgr)d.GetLayerManager();
            layers.AddLayer("DSTU_MAIN", "Основні лінії форми 1", 0, 0, 3);
            layers.AddLayer("DSTU_THIN", "Тонкі лінії форми 1", 0, 0, 1);
            layers.AddLayer("DSTU_TEXT", "Написи та пов'язані властивості", 0, 0, 1);
            CustomPropertyManager cp = d.Extension.CustomPropertyManager[""];
            foreach (string p in Properties)
            {
                cp.Add3(p, 30, "", 2);
            }

            cp.Add3("TemplateStandard", 30, "ДСТУ ГОСТ 2.104:2006; форма 1", 2);
        }

        public static void Run(string folder, string proofFolder)
        {
            Directory.CreateDirectory(folder);
            Directory.CreateDirectory(Path.Combine(folder, "Formats"));
            Directory.CreateDirectory(proofFolder);
            string seed = Path.Combine(folder, "A3.landscape.drwdot");
            using (var host = new NativeHost())
            {
                var sw = host.Application;
                foreach (var spec in Specs)
                {
                    ModelDoc2 doc = null;
                    try
                    {
                        Console.WriteLine("Creating " + spec.Name);
                        Console.WriteLine("TEMPLATE creating seed");
                        doc = sw.NewDocument(seed, 0, 0, 0) as ModelDoc2;
                        if (doc == null)
                        {
                            throw new InvalidOperationException("Cannot create blank format seed.");
                        }

                        doc.Visible = true;
                        var drawing = (DrawingDoc)doc;
                        var sheet = (Sheet)drawing.GetCurrentSheet();
                        Console.WriteLine("TEMPLATE sizing sheet");
                        if (!sheet.SetSize(spec.Paper, spec.W / 1000, spec.H / 1000))
                        {
                            throw new InvalidOperationException("Cannot size sheet.");
                        }

                        Configure(doc);
                        drawing.ActivateView("");
                        doc.ClearSelection2(true);
                        drawing.EditTemplate();
                        doc.Extension.SelectAll();
                        doc.EditDelete();
                        doc.ClearSelection2(true);
                        Console.WriteLine("TEMPLATE drawing frame");
                        DrawGeometry(doc, spec);
                        Console.WriteLine("TEMPLATE adding fields");
                        foreach (var cell in Cells(spec))
                        {
                            AddCell(doc, spec, cell);
                        }

                        ((LayerMgr)doc.GetLayerManager()).SetCurrentLayer("-None-");
                        drawing.EditSheet();
                        doc.ForceRebuild3(false);
                        string format = Path.Combine(folder, "Formats", spec.Name + ".slddrt");
                        Console.WriteLine("TEMPLATE saving format");
                        if (!sheet.SaveFormat(format))
                        {
                            throw new InvalidOperationException("Cannot save sheet format.");
                        }

                        sheet.SetTemplateName(format);
                        string path = Path.Combine(folder, spec.Name + ".drwdot");
                        Console.WriteLine("TEMPLATE saving template");
                        Save(doc, path);
                        sw.CloseDoc(doc.GetTitle());
                        doc = null;
                        doc = sw.NewDocument(path, spec.Paper, spec.W / 1000, spec.H / 1000) as ModelDoc2;
                        sheet = (Sheet)((DrawingDoc)doc).GetCurrentSheet();
                        var properties = (double[])sheet.GetProperties();
                        if (Math.Abs(properties[5] - spec.W / 1000) > 1e-8 || Math.Abs(properties[6] - spec.H / 1000) > 1e-8)
                        {
                            throw new InvalidOperationException("Template size verification failed.");
                        }

                        Save(doc, Path.Combine(proofFolder, spec.Name + ".pdf"));
                        Console.WriteLine("Verified " + spec.Name + " " + spec.W + "x" + spec.H + " mm");
                    }
                    finally
                    {
                        if (doc != null)
                        {
                            sw.CloseDoc(doc.GetTitle());
                        }
                    }
                }
            }
        }
    }
}
