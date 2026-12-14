using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Examples.Html {
    internal static partial class Html {
        public static void Example_Html08_SemanticsAndCitations(string folderPath, bool openWord) {
            Console.WriteLine("[*] HTML Semantics: blockquote/cite, abbr/dfn, figure");

            string htmlPath = Path.Combine(AppContext.BaseDirectory, "Converters", "Html", "Content", "v1-footnotes-citations.html");
            if (!File.Exists(htmlPath))
                throw new FileNotFoundException($"Missing test input: {htmlPath}");
            string html = File.ReadAllText(htmlPath);

            using var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            string docxPath = Path.Combine(folderPath, "Html08_SemanticsAndCitations.docx");
            doc.Save(docxPath);

            string htmlOut = Path.Combine(folderPath, "Html08_SemanticsAndCitations.roundtrip.html");
            File.WriteAllText(htmlOut, doc.ToHtml(new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Inline } }));

            Console.WriteLine($"✓ Created: {docxPath}");
            Console.WriteLine($"✓ Round-trip HTML: {htmlOut}");

            if (openWord) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(docxPath) { UseShellExecute = true });
            }
        }
    }
}
