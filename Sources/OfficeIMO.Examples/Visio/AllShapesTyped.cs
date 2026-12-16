using OfficeIMO.Visio;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Same as AllShapes but authored in the canonical Visio style:
    /// shapes are "typed" via masters and page instances carry minimal deltas.
    /// </summary>
    public static class AllShapesTyped {
        public static void Example_AllShapes_Typed(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - All shapes (typed, master-based)");
            string filePath = Path.Combine(folderPath, "All Shapes - Typed.vsdx");

            var doc = VisioDocument.Create(filePath);
            // Typed example: rely on masters; emit full instance cells for clarity
            doc.UseMastersByDefault = true;
            doc.WriteMasterDeltasOnly = false;
            doc.RequestRecalcOnOpen();

            // Learn supported master names from sample VSDX files; generated output still comes from OfficeIMO code.
            try {
                string baseDir = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "VisioTemplates"));
                string[] candidates = {
                    Path.Combine(baseDir, "DrawingWithShapes.vsdx"),
                    Path.Combine(baseDir, "DrawingWithLotsOfShapresAndArrows.vsdx")
                };
                foreach (var c in candidates) if (File.Exists(c)) doc.ImportMasters(c);
            } catch { /* optional */ }

            var page = doc.AddPage("All Shapes (Typed)", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21.0));
            page.DefaultUnit = VisioMeasurementUnit.Centimeters;
            page.ScaleMeasurementUnit = VisioMeasurementUnit.Centimeters;

            double row1Top = 4.25; // upper row
            double row2Top = 10.5; // lower row

            var rect = page.AddRectangle(OfficeLength.Centimeters(2.0), OfficeLength.Centimeters(row1Top + 0.5), OfficeLength.Centimeters(4.0), OfficeLength.Centimeters(2.5), "Rectangle");
            rect.FillColor = Color.LightBlue; rect.StrokeColor = Color.DarkBlue; rect.StrokeWidth = OfficeLength.Inches(0.02);
            var square = page.AddSquare(OfficeLength.Centimeters(8.25), OfficeLength.Centimeters(row1Top), OfficeLength.Centimeters(3.5), "Square");
            square.FillColor = Color.Beige; square.StrokeColor = Color.Brown; square.StrokeWidth = OfficeLength.Inches(0.02);
            var circle = page.AddCircle(OfficeLength.Centimeters(14.25), OfficeLength.Centimeters(row1Top), OfficeLength.Centimeters(3.5), "Circle");
            circle.FillColor = Color.LightGreen; circle.StrokeColor = Color.DarkGreen; circle.StrokeWidth = OfficeLength.Inches(0.02);
            var ellipse = page.AddEllipse(OfficeLength.Centimeters(19.75), OfficeLength.Centimeters(row1Top + 0.25), OfficeLength.Centimeters(4.5), OfficeLength.Centimeters(3.0), "Ellipse");
            ellipse.FillColor = Color.MistyRose; ellipse.StrokeColor = Color.IndianRed; ellipse.StrokeWidth = OfficeLength.Inches(0.02);
            var diamond = page.AddDiamond(OfficeLength.Centimeters(25.25), OfficeLength.Centimeters(row1Top + 0.25), OfficeLength.Centimeters(3.5), OfficeLength.Centimeters(3.0), "Diamond");
            diamond.FillColor = Color.Lavender; diamond.StrokeColor = Color.MediumPurple; diamond.StrokeWidth = OfficeLength.Inches(0.02);

            var triangle = page.AddTriangle(OfficeLength.Centimeters(4.5), OfficeLength.Centimeters(row2Top), OfficeLength.Centimeters(4.0), OfficeLength.Centimeters(3.0), "Triangle");
            triangle.FillColor = Color.LightGoldenrodYellow; triangle.StrokeColor = Color.Goldenrod; triangle.StrokeWidth = OfficeLength.Inches(0.02);
            var endShape = page.AddRectangle(OfficeLength.Centimeters(15.75), OfficeLength.Centimeters(row2Top), OfficeLength.Centimeters(4.5), OfficeLength.Centimeters(3.0), "End");
            endShape.FillColor = Color.LightGray; endShape.StrokeColor = Color.DimGray; endShape.StrokeWidth = OfficeLength.Inches(0.02);

            // No explicit connection-point handling; AddConnector ensures side glue internally when sides are specified

            page.AddConnector(rect, square, new VisioConnectorOptions { Kind = OfficeConnectorKind.Straight, StartSide = VisioSide.Right, EndSide = VisioSide.Left, StrokeColor = Color.Blue });
            page.AddConnector(square, circle, new VisioConnectorOptions { Kind = OfficeConnectorKind.Straight, StartSide = VisioSide.Right, EndSide = VisioSide.Left, StrokeColor = Color.DarkCyan });
            page.AddConnector(circle, ellipse, new VisioConnectorOptions { Kind = OfficeConnectorKind.Straight, StartSide = VisioSide.Right, EndSide = VisioSide.Left, StrokeColor = Color.DarkOrange });
            page.AddConnector(diamond, endShape, new VisioConnectorOptions { Kind = OfficeConnectorKind.Straight, StartSide = VisioSide.Right, EndSide = VisioSide.Left, StrokeColor = Color.DarkRed });

            // Page 3: connector variants (straight, right-angle, curved, dynamic)
            var page3 = doc.AddPage("Connectors", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21.0));
            page3.DefaultUnit = VisioMeasurementUnit.Centimeters;
            page3.ScaleMeasurementUnit = VisioMeasurementUnit.Centimeters;
            VisioShape MakeBox(double left, double top, double w, double h, string text, Color fill, Color line) {
                var s = page3.AddRectangle(OfficeLength.Centimeters(left), OfficeLength.Centimeters(top), OfficeLength.Centimeters(w), OfficeLength.Centimeters(h), text);
                s.FillColor = fill; s.StrokeColor = line; s.StrokeWidth = OfficeLength.Inches(0.02);
                return s;
            }
            double wB = 3.5, hB = 2.5;
            double topA = 3.75, topB = 6.25, topC = 8.75, topD = 11.25;
            double topB_R = topB - 1.0;
            double topC_R = topC + 1.0;
            double topD_R = topD - 0.5;
            double xL = 5.25, xR = 16.25;
            var aL = MakeBox(xL, topA, wB, hB, "Straight-L", Color.FromRgb(230, 240, 255), Color.SteelBlue);
            var aR = MakeBox(xR, topA, wB, hB, "Straight-R", Color.FromRgb(230, 240, 255), Color.SteelBlue);
            var bL = MakeBox(xL, topB, wB, hB, "Right-L", Color.FromRgb(255, 240, 230), Color.Peru);
            var bR = MakeBox(xR, topB_R, wB, hB, "Right-R", Color.FromRgb(255, 240, 230), Color.Peru);
            var cL = MakeBox(xL, topC, wB, hB, "Curved-L", Color.FromRgb(235, 255, 235), Color.ForestGreen);
            var cR = MakeBox(xR, topC_R, wB, hB, "Curved-R", Color.FromRgb(235, 255, 235), Color.ForestGreen);
            var dL = MakeBox(xL, topD, wB, hB, "Dynamic-L", Color.FromRgb(245, 245, 245), Color.DimGray);
            var dR = MakeBox(xR, topD_R, wB, hB, "Dynamic-R", Color.FromRgb(245, 245, 245), Color.DimGray);

            VisioConnector Glue(VisioShape left, VisioShape right, OfficeConnectorKind? kind, Color color) =>
                page3.AddConnector(left, right, new VisioConnectorOptions {
                    Kind = kind, // null keeps Visio's dynamic routing
                    StartSide = VisioSide.Right,
                    EndSide = VisioSide.Left,
                    StrokeColor = color,
                    StrokeWidth = OfficeLength.Inches(0.02)
                });

            Glue(aL, aR, OfficeConnectorKind.Straight, Color.SteelBlue);
            Glue(bL, bR, OfficeConnectorKind.Elbow, Color.Teal);
            Glue(cL, cR, OfficeConnectorKind.Curved, Color.DarkOrange);
            Glue(dL, dR, null, Color.DarkRed);

            doc.Save();
            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
