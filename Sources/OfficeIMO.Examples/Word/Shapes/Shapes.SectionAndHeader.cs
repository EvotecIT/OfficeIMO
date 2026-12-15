using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Shapes {
        internal static void Example_AddShapesInSectionAndHeader(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with shapes in section and header");
            string filePath = System.IO.Path.Combine(folderPath, "DocumentWithSectionAndHeaderShapes.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var section = document.Sections[0];
                section.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(25), new WordShapeOptions { FillColor = Color.Red, StrokeColor = Color.Black, Vml = true });
                section.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(20), new WordShapeOptions { FillColor = Color.Yellow, StrokeColor = Color.Purple, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                section.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40));

                var defaultHeader = RequireDefaultSectionHeader(section, "Section 0 default header");
                defaultHeader.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20), new WordShapeOptions { FillColor = Color.Blue, StrokeColor = Color.Black, Vml = true });
                defaultHeader.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(25), OfficeIMO.OfficeLength.Points(15), new WordShapeOptions { FillColor = Color.Green, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                defaultHeader.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }

        private static WordHeader RequireDefaultSectionHeader(WordSection section, string description) {
            ArgumentNullException.ThrowIfNull(section);

            var header = section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
            if (header == null) {
                throw new InvalidOperationException($"{description} is not available.");
            }

            return header;
        }
    }
}
