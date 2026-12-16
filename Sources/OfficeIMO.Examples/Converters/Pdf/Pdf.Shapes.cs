using OfficeIMO.Word.Pdf;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class Pdf {
        public static void Example_SaveShapes(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with shapes and exporting to PDF");
            string docPath = Path.Combine(folderPath, "ExportShapesToPdf.docx");
            string pdfPath = Path.Combine(folderPath, "ExportShapesToPdf.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                var paragraph = document.AddParagraph();
                paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), new WordShapeOptions { FillColor = Color.Cyan, StrokeColor = Color.Black, StrokeWidth = OfficeIMO.OfficeLength.Points(1), Vml = true });
                paragraph.AddLine(OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(50), Color.Red, OfficeIMO.OfficeLength.Points(2));
                document.Save();
                document.SaveAsPdf(pdfPath);
            }
        }
    }
}
