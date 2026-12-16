using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Images {
        internal static void Example_DrawingVsVml(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating DrawingML and VML sample documents");

            string assets = Path.Combine(Directory.GetCurrentDirectory(), "Assets");
            string img = Path.Combine(assets, "OfficeIMO.png");

            string drawingFile = Path.Combine(folderPath, "DrawingVsVml.Drawing.docx");
            using (WordDocument doc = WordDocument.Create(drawingFile)) {
                doc.AddParagraph().AddImage(img);
                doc.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40));
                doc.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30));
                doc.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(30));
                doc.AddTextBox("Text");
                doc.Save();
            }

            string vmlFile = Path.Combine(folderPath, "DrawingVsVml.Vml.docx");
            using (WordDocument doc = WordDocument.Create(vmlFile)) {
                doc.AddImage(img,options:new OfficeIMO.Word.WordImageOptions { Vml = true });
                doc.AddShape(OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Red, StrokeColor = Color.Blue, Vml = true });
                doc.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Green, StrokeColor = Color.Black, Vml = true });
                doc.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { FillColor = Color.Yellow, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), ArcSize = 0.3, Vml = true });
                doc.AddTextBox("Text", new WordTextBoxOptions { Vml = true });
                doc.Save();
            }

            using (WordDocument doc = WordDocument.Load(drawingFile)) {
                Console.WriteLine($"DrawingML -> Images: {doc.Images.Count}, Shapes: {doc.Shapes.Count}, TextBoxes: {doc.TextBoxes.Count}");
            }

            using (WordDocument doc = WordDocument.Load(vmlFile)) {
                Console.WriteLine($"VML -> Images: {doc.Images.Count}, Shapes: {doc.Shapes.Count}, TextBoxes: {doc.TextBoxes.Count}");
            }

            if (openWord) {
                Console.WriteLine("OpenWord flag is set but opening is not implemented in this environment.");
            }
        }
    }
}

