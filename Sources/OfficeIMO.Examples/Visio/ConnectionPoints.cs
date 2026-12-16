using OfficeIMO.Visio;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Demonstrates creating shapes with connection points and connecting them.
    /// </summary>
    public static class ConnectionPoints {
        public static void Example_ConnectionPoints(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Connection points");
            string filePath = Path.Combine(folderPath, "Connection Points.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Page-1", OfficeLength.Inches(8.5), OfficeLength.Inches(11));

            VisioShape left = page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), "Left");
            left.ConnectionPoints.Add(new VisioConnectionPoint(OfficeLength.Inches(2), OfficeLength.Inches(1), 1, 0));

            VisioShape right = page.AddRectangle(OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), "Right");
            right.ConnectionPoints.Add(new VisioConnectionPoint(OfficeLength.Inches(0), OfficeLength.Inches(1), -1, 0));

            VisioConnector connector = page.AddConnector(left, right);
            connector.StartConnectionPoint = left.ConnectionPoints[0];
            connector.EndConnectionPoint = right.ConnectionPoints[0];

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
