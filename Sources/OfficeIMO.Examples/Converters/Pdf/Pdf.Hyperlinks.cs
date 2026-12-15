using OfficeIMO.Word.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Pdf {
        public static void Example_SaveAsPdfWithHyperlinks(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with hyperlinks and exporting to PDF");
            string docPath = Path.Combine(folderPath, "HyperlinksToPdf.docx");
            string pdfPath = Path.Combine(folderPath, "HyperlinksToPdf.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddHyperlink("OfficeIMO", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });
                document.AddHyperlink("Email", new Uri("mailto:kontakt@evotec.pl"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });
                document.Save();
                document.SaveAsPdf(pdfPath);
            }
        }
    }
}
