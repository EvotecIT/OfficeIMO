using OfficeIMO.Visio;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Demonstrates connecting two colored rectangles with a styled connector.
    /// </summary>
    public static class ConnectRectangles {
        public static void Example_ConnectRectangles(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Connecting rectangles");
            string filePath = Path.Combine(folderPath, "Connect Rectangles.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            document.RequestRecalcOnOpen();
            VisioPage page = document.AddPage("Page-1", OfficeLength.Inches(8.5), OfficeLength.Inches(11));

            VisioShape start = page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start");
            start.FillColor = Color.LightGreen;
            start.StrokeColor = Color.DarkGreen;
            start.StrokeWidth = OfficeLength.Inches(0.025);

            VisioShape end = page.AddRectangle(OfficeLength.Inches(4.5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "End");
            end.FillColor = Color.LightCoral;
            end.StrokeColor = Color.DarkRed;
            end.StrokeWidth = OfficeLength.Inches(0.025);

            page.AddConnector(start, end, new VisioConnectorOptions {
                StrokeColor = Color.Blue,
                StrokeWidth = OfficeLength.Inches(0.02),
                Kind = OfficeConnectorKind.Elbow,
                StartArrow = OfficeLineMarkerKind.Arrow,
                EndArrow = OfficeLineMarkerKind.Triangle,
                Label = "Start to End"
            });
            
            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
