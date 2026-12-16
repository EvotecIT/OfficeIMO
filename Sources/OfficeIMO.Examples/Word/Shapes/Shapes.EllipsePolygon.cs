using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Shapes {
        internal static void Example_AddEllipseAndPolygon(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with ellipse and polygon shapes");
            string filePath = System.IO.Path.Combine(folderPath, "DocumentWithEllipsePolygon.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Paragraph with shapes");
                paragraph.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Red, Vml = true });
                paragraph.AddPolygon("0,0 40,0 40,40 0,40", Color.Lime, Color.Blue);
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
