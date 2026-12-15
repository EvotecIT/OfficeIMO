using OfficeIMO.Word;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Shapes {
        internal static void Example_RemoveShape(string folderPath, bool openWord) {
            Console.WriteLine("[*] Demonstrating removing a shape");
            string filePath = System.IO.Path.Combine(folderPath, "DocumentRemoveShape.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var p = document.AddParagraph("Shape will be removed");
                var shape = p.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(70), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#CCCCCC"), Vml = true });
                Console.WriteLine($"Shape size: {shape.Width}x{shape.Height}");

                shape.Remove();

                p.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#FF9900"), Vml = true });
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
