using OfficeIMO.Visio;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Comprehensive example demonstrating various shapes with colors, styles, and connectors.
    /// </summary>
    public static class ComprehensiveColoredShapes {
        public static void Example_ComprehensiveColoredShapes(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Comprehensive Colored Shapes");
            string filePath = Path.Combine(folderPath, "Comprehensive Colored Shapes.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            document.RequestRecalcOnOpen();
            VisioPage page = document.AddPage("Colored Shapes", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21));
            page.DefaultUnit = VisioMeasurementUnit.Centimeters;
            page.ScaleMeasurementUnit = VisioMeasurementUnit.Centimeters;

            // Positions are the top-left corner of each box, measured from the page's top-left corner, in inches.
            VisioShape AddBox(double left, double top, double width, double height, string text, Color fill, Color stroke, double strokeWidthInches) {
                VisioShape shape = page.AddRectangle(OfficeLength.Inches(left), OfficeLength.Inches(top), OfficeLength.Inches(width), OfficeLength.Inches(height), text);
                shape.FillColor = fill;
                shape.StrokeColor = stroke;
                shape.StrokeWidth = OfficeLength.Inches(strokeWidthInches);
                return shape;
            }

            // Row 1: Basic colored rectangles
            AddBox(0.75, 0.75, 1.5, 1, "Blue", Color.LightBlue, Color.DarkBlue, 0.02);
            AddBox(2.75, 0.75, 1.5, 1, "Green", Color.LightGreen, Color.DarkGreen, 0.03);
            AddBox(4.75, 0.75, 1.5, 1, "Red", Color.LightPink, Color.DarkRed, 0.025);
            AddBox(6.75, 0.75, 1.5, 1, "Yellow", Color.LightYellow, Color.Orange, 0.02);
            AddBox(8.75, 0.75, 1.5, 1, "Purple", Color.Lavender, Color.Purple, 0.03);

            // Row 2: Different line styles
            VisioShape dashedRect = AddBox(0.75, 2.75, 1.5, 1, "Dashed", Color.LightCyan, Color.Black, 0.02);
            dashedRect.StrokeDashStyle = OfficeStrokeDashStyle.Dash;

            AddBox(2.75, 2.75, 1.5, 1, "Thick", Color.Beige, Color.Brown, 0.08);

            VisioShape noFillRect = AddBox(4.75, 2.75, 1.5, 1, "No Fill", Color.Transparent, Color.Navy, 0.04);
            noFillRect.FillPattern = 0; // No fill

            AddBox(6.75, 2.75, 1.5, 1, "Gradient", Color.FromRgb(200, 220, 255), Color.SteelBlue, 0.025);
            AddBox(8.75, 2.75, 1.5, 1, "Gray", Color.LightGray, Color.DarkGray, 0.02);

            // Row 3: Larger shapes with data
            VisioShape dataShape1 = AddBox(1.5, 4.5, 2, 1.5, "Data Box 1", Color.FromRgb(255, 245, 230), Color.Coral, 0.03);
            dataShape1.SetShapeData("Type", "Process");
            dataShape1.SetShapeData("Status", "Active");
            dataShape1.SetShapeData("Owner", "Team A");

            VisioShape dataShape2 = AddBox(4.5, 4.5, 2, 1.5, "Data Box 2", Color.FromRgb(240, 255, 240), Color.ForestGreen, 0.03);
            dataShape2.SetShapeData("Type", "Database");
            dataShape2.SetShapeData("Status", "Online");
            dataShape2.SetShapeData("Size", "Large");

            VisioShape dataShape3 = AddBox(7.5, 4.5, 2, 1.5, "Data Box 3", Color.FromRgb(255, 240, 245), Color.MediumVioletRed, 0.03);
            dataShape3.SetShapeData("Type", "Output");
            dataShape3.SetShapeData("Status", "Complete");
            dataShape3.SetShapeData("Format", "PDF");

            // Connectors between the data shapes
            page.AddConnector(dataShape1, dataShape2, new VisioConnectorOptions {
                StrokeColor = Color.Blue,
                StrokeWidth = OfficeLength.Inches(0.02),
                EndArrow = OfficeLineMarkerKind.Arrow
            });
            page.AddConnector(dataShape2, dataShape3, new VisioConnectorOptions {
                StrokeColor = Color.Green,
                StrokeWidth = OfficeLength.Inches(0.02),
                EndArrow = OfficeLineMarkerKind.Arrow
            });

            // Row 4: Special effects
            AddBox(1.1, 6.5, 1.8, 1.2, "Shadow", Color.FromRgb(240, 240, 240), Color.Black, 0.01);
            AddBox(3.6, 6.5, 1.8, 1.2, "Rounded", Color.SkyBlue, Color.DodgerBlue, 0.025);
            VisioShape dottedShape = AddBox(6.1, 6.5, 1.8, 1.2, "Dotted", Color.Wheat, Color.SaddleBrown, 0.015);
            dottedShape.StrokeDashStyle = OfficeStrokeDashStyle.Dot;
            AddBox(8.6, 6.5, 1.8, 1.2, "50% Trans", Color.FromRgba(0, 0, 255, 128), Color.Blue, 0.02);

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
