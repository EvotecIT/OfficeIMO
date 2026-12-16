using OfficeIMO.Drawing;
using OfficeIMO.Visio;

namespace OfficeIMO.Examples.Visio {
    public static class FluentBasicVisio {
        public static void Example_FluentBasicVisio(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Fluent basic diagram");
            string filePath = Path.Combine(folderPath, "Fluent Basic Visio.vsdx");

            var doc = VisioDocument.Create(filePath);
            doc.Properties.Title = "Fluent Visio";
            doc.Properties.Author = "OfficeIMO";
            VisioPage page = doc.AddPage("Page-1");
            VisioShape start = page.AddRectangle(OfficeLength.Inches(0), OfficeLength.Inches(9.5), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start", "S1");
            VisioShape decision = page.AddDiamond(OfficeLength.Inches(3), OfficeLength.Inches(8.5), OfficeLength.Inches(2), OfficeLength.Inches(2), "Decision", "D1");
            VisioShape end = page.AddEllipse(OfficeLength.Inches(6), OfficeLength.Inches(9), OfficeLength.Inches(2), OfficeLength.Inches(1), "End", "E1");
            page.AddConnector(start, decision, new VisioConnectorOptions { Kind = OfficeConnectorKind.Elbow, EndArrow = OfficeLineMarkerKind.Triangle });
            page.AddConnector(decision, end, new VisioConnectorOptions { Kind = OfficeConnectorKind.Elbow, EndArrow = OfficeLineMarkerKind.Triangle, Label = "Yes" });
            doc.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}

