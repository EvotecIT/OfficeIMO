using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Shapes {
        internal static void Example_LoadShapes(string folderPath, bool openWord) {
            Console.WriteLine("[*] Loading document and reading shapes");
            string filePath = System.IO.Path.Combine(folderPath, "DocumentWithShapesToLoad.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Shape one").AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(90), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#00FFFF"), Vml = true });
                document.AddParagraph("Shape two").AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(60), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#FF00FF"), Vml = true });
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                foreach (var paragraph in document.Paragraphs) {
                    if (paragraph.IsShape) {
                        var shape = Guard.NotNull(paragraph.Shape, "Paragraph flagged as shape should expose shape information.");
                        Console.WriteLine($"Found shape {shape.Width}x{shape.Height}");
                    }
                }
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
