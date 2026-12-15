using OfficeIMO.Examples.Utils;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Pdf {
        // TODO: Add more example methods as needed
        public static void Example_PdfInterface(string folderPath, bool openWord) {
            // Placeholder for PDF interface example
            Example_SaveAsPdf(folderPath, openWord);
        }
        
        public static void Example_SaveAsPdf(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document and exporting to PDF");
            string docPath = Path.Combine(folderPath, "ExportToPdf.docx");
            string pdfPath = Path.Combine(folderPath, "ExportToPdf.pdf");
            string imagePath = Path.Combine(Directory.GetCurrentDirectory(), "Images", "EvotecLogo.png");

            using (WordDocument document = WordDocument.Create(docPath)) {
                var defaultHeader = document.PageSetup.Header;
                defaultHeader.AddParagraph("Example Header");
                WordTable headerTable = defaultHeader.AddTable(1, 1);
                headerTable.Rows[0].Cells[0].Paragraphs[0].Text = "H1";
                var defaultFooter = document.PageSetup.Footer;
                defaultFooter.AddParagraph("Example Footer");
                WordTable footerTable = defaultFooter.AddTable(1, 1);
                footerTable.Rows[0].Cells[0].Paragraphs[0].Text = "F1";

                WordParagraph heading = document.AddParagraph("Sample Heading");
                heading.Style = WordParagraphStyles.Heading1;

                WordParagraph formatted = document.AddParagraph("Bold Italic Underlined Centered");
                formatted.Bold = true;
                formatted.Italic = true;
                formatted.UnderlineStyle = OfficeTextDecorationStyle.Single;
                formatted.Alignment = OfficeAlignment.Center;

                WordList list = document.AddList(WordListStyle.ArticleSections);
                list.AddItem("First Item");
                list.AddItem("Second Item");

                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "A1";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "B1";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "A2";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "B2";
                WordTable nested = table.Rows[0].Cells[0].AddTable(1, 1);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "N1";

                document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
                document.AddHyperlink("OfficeIMO", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    PageSize = global::OfficeIMO.OfficePageSizes.A4,
                    Orientation = OfficePageOrientation.Landscape,
                    Margins = new global::OfficeIMO.OfficeInsets(
left: OfficeIMO.OfficeLength.Centimeters(2),top: OfficeIMO.OfficeLength.Centimeters(2),right: OfficeIMO.OfficeLength.Centimeters(2),bottom: OfficeIMO.OfficeLength.Centimeters(1))
                });
            }
        }

        public static void Example_SaveAsPdfInMemory(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document and exporting to in-memory PDF");
            string docPath = Path.Combine(folderPath, "ExportToPdfInMemory.docx");
            string pdfPath = Path.Combine(folderPath, "ExportToPdfInMemory.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph("Hello World");
                document.Save();

                using (MemoryStream pdfStream = new MemoryStream()) {
                    document.SaveAsPdf(pdfStream, new WordPdfExportOptions {
                        PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(500))
                    });
                    File.WriteAllBytes(pdfPath, pdfStream.ToArray());
                }
            }
        }

        public static void Example_ToPdfByteArray(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document and exporting to PDF byte array");
            string docPath = Path.Combine(folderPath, "ExportToPdfBytes.docx");
            string pdfPath = Path.Combine(folderPath, "ExportToPdfBytes.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph("Hello World");
                document.Save();

                byte[] pdfBytes = document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
                File.WriteAllBytes(pdfPath, pdfBytes);
            }
        }
    }
}
