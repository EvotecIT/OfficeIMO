using OfficeIMO.Visio;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class BackgroundPages {
        public static void Example_BackgroundPages(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Background pages");
            string filePath = Path.Combine(folderPath, "Background Pages.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage background = document.AddBackgroundPage("Brand background", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            background.AddRectangle(OfficeLength.Inches(0.25), OfficeLength.Inches(0.225), OfficeLength.Inches(10.5), OfficeLength.Inches(0.45), "OfficeIMO generated diagram")
                .Protect(protection => protection.Size().Position().Text().Selection())
                .FillColor = Color.LightBlue;
            background.AddRectangle(OfficeLength.Inches(0.25), OfficeLength.Inches(8.025), OfficeLength.Inches(10.5), OfficeLength.Inches(0.25), string.Empty).FillColor = Color.LightGray;

            VisioPage architecture = document.AddPage("Architecture", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            architecture.BackgroundPage(background);
            VisioShape api = architecture.AddRectangle(OfficeLength.Inches(2.4), OfficeLength.Inches(3.2), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "API");
            VisioShape worker = architecture.AddRectangle(OfficeLength.Inches(6.4), OfficeLength.Inches(3.2), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Worker");
            architecture.AddConnector(api, worker, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left, Label = "queue" });

            VisioPage operations = document.AddPage("Operations", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            operations.BackgroundPage(background);
            operations.AddRectangle(OfficeLength.Inches(4.4), OfficeLength.Inches(3.2), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Runbook");

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
