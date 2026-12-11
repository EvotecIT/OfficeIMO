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
            document
                .ConfigureProperties(info => { info.Title("Basic Visio"); info.Author("OfficeIMO"); })
                .AddPage("Page-1", OfficeLength.Inches(8.5), OfficeLength.Inches(11), VisioMeasurementUnit.Inches, configure: p => {
                    p.AddRectangle("start", OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Rectangle");
                    p.GetShape("start", s => {
                        s.Fill(Color.LightBlue);
                        s.Stroke(Color.DarkBlue, 0.02);
                        s.FontFamily("Aptos");
                        s.FontSize(14);
                        s.TextColor(Color.DarkBlue);
                        s.Bold();
                        s.Italic();
                        s.Underline(OfficeTextDecorationStyle.Double);
                        s.Strikethrough(OfficeTextDecorationStyle.Single);
                        s.Baseline(OfficeTextBaseline.Superscript);
                        s.Capitalization(VisioTextCapitalization.AllCaps);
                        s.TransformTextCase(OfficeTextCase.TitleCase);
                    });
                });
            document.Save();
            document.SaveAsImage(Path.Combine(folderPath, "Basic Visio.svg"), new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg });
            document.SaveAsImage(Path.Combine(folderPath, "Basic Visio.png"), new VisioImageExportOptions { Scale = 1.5D });

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}

