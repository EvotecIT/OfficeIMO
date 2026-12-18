using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Word {
    internal static partial class Pdf {
        public static void Example_SaveAsPdfWithMetadataOverrides(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with overridden metadata and exporting to PDF");
            string docPath = Path.Combine(folderPath, "PdfWithMetadataOverrides.docx");
            string pdfPath = Path.Combine(folderPath, "PdfWithMetadataOverrides.pdf");
            using (WordDocument document = WordDocument.Create(docPath)) {
                document.Properties.Title = "Original Title";
                document.Properties.Author = "Original Author";
                document.Properties.Subject = "Original Subject";
                document.Properties.Keywords = "orig1, orig2";
                document.AddParagraph("Test");
                document.Save();
                var options = new WordPdfExportOptions {
                    PdfOptions = new PdfCreateOptions {
                        Properties = new PdfDocumentProperties {
                            Title = "Pdf Title",
                            Author = "Pdf Author",
                            Subject = "Pdf Subject",
                            Keywords = "keyword1, keyword2"
                        }
                    }
                };
                document.SaveAsPdf(pdfPath, options);
            }
        }
    }
}
