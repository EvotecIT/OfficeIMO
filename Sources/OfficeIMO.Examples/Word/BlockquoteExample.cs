using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Examples.Word {
    internal static class BlockquoteExample {
        public static void Example_BlockquoteRoundTrip(string folderPath, bool openWord) {
            Console.WriteLine("[*] Blockquote round-trip HTML <-> Word");

            string html = "<blockquote>Quoted text</blockquote>";
            using (WordDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions())) {
                string docPath = Path.Combine(folderPath, "Blockquote.docx");
                document.Save(docPath);
                Console.WriteLine($"✓ Created: {docPath}");

                string roundTrip = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Inline } });
                Console.WriteLine("Round-trip HTML:");
                Console.WriteLine(roundTrip);
            }
        }
    }
}
