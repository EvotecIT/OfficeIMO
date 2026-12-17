using OfficeIMO.Visio;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Demonstrates basic <see cref="VisioDocument"/> usage with colors.
    /// </summary>
    public static class BasicVisioDocument {
        public static void Example_BasicVisio(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Creating basic document");
            string filePath = Path.Combine(folderPath, "Basic Visio.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            document.Properties.Title = "Basic Visio";
            document.Properties.Author = "OfficeIMO";
            VisioPage page = document.AddPage("Page-1", OfficeLength.Inches(8.5), OfficeLength.Inches(11));
            page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(8.5), OfficeLength.Inches(2), OfficeLength.Inches(1), "Rectangle", "start")
                .FillColor(Color.LightBlue)
                .StrokeColor(Color.DarkBlue)
                .StrokeWidth(OfficeLength.Inches(0.02))
                .FontFamily("Aptos")
                .FontSize(OfficeLength.Points(14))
                .TextColor(Color.DarkBlue)
                .Bold()
                .Italic()
                .UnderlineStyle(OfficeTextDecorationStyle.Double)
                .StrikethroughStyle(OfficeTextDecorationStyle.Single)
                .Baseline(OfficeTextBaseline.Superscript)
                .Capitalization(VisioTextCapitalization.AllCaps)
                .TransformTextCase(OfficeTextCase.TitleCase);
            document.Save();
            document.SaveAsImage(Path.Combine(folderPath, "Basic Visio.svg"), new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg });
            document.SaveAsImage(Path.Combine(folderPath, "Basic Visio.png"), new VisioImageExportOptions { Scale = 1.5D });

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}

