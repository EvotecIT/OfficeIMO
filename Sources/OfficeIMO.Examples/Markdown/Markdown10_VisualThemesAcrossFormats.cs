using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown10_VisualThemesAcrossFormats {
        public static void Example_SharedVisualTheme(string folderPath, bool openWord) {
            Console.WriteLine("[*] Markdown: Shared visual theme across HTML, PDF, and Word");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);

            MarkdownVisualTheme theme = MarkdownVisualTheme.Report()
                .WithColorScheme(MarkdownColorSchemeKind.Emerald)
                .WithColors(accent: "SeaGreen", heading: "#064e3b")
                .WithTable(table => {
                    table.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.9);
                    table.CellPaddingX = global::OfficeIMO.OfficeLength.Points(8);
                    table.CellPaddingY = global::OfficeIMO.OfficeLength.Points(6);
                    table.BandedRows = true;
                });

            MarkdownDocument doc = MarkdownDocument.Create();
            doc.FrontMatter(new { title = "Shared Theme Report", theme = "report", scheme = "emerald" });
            doc.AddHeading("Shared Theme Report", 1);
            doc.AddTableOfContents(new MarkdownTocOptions { MinLevel = 2, Layout = MarkdownTocLayout.Panel, Title = "Contents", PlaceAtTop = true });
            doc.AddParagraph("One Markdown AST can now drive HTML, PDF, and Word with a single shared visual theme.");
            doc.AddHeading("Evidence", 2);
            doc.AddList(ul => ul
                .Item("Headings use the same accent family.")
                .Item("Tables share borders, header colors, padding, and row stripes.")
                .Item("Code, quotes, callouts, and links follow the same palette."));
            doc.AddTable(t => t
                .Headers("Surface", "Save API", "Theme source")
                .Row("Markdown", "SaveAsMarkdown", "semantic source")
                .Row("HTML", "SaveAsHtml", "HtmlOptions.Theme")
                .Row("PDF", "SaveAsPdf", "MarkdownPdfExportOptions.Theme")
                .Row("Word", "ToWordDocument", "MarkdownWordExportOptions.Theme"));
            doc.AddCallout("success", "Consistent visuals", "The same theme object controls the conversion-specific renderer details.");
            doc.AddHeading("Code", 2);
            doc.AddCode("csharp", """
var theme = MarkdownVisualTheme.Report()
    .WithColorScheme(MarkdownColorSchemeKind.Emerald)
    .WithColors(accent: "SeaGreen", heading: "#064e3b")
    .WithTable(table => table.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.9));

doc.SaveAsHtml(htmlPath, new HtmlOptions { Theme = theme });
doc.SaveAsPdf(pdfPath, new MarkdownPdfExportOptions { Theme = theme });
using var word = doc.ToWordDocument(new MarkdownToWordOptions { Theme = theme });
word.SaveCopy(docxPath);
""");

            string mdPath = Path.Combine(mdFolder, "Markdown_SharedVisualTheme.md");
            string htmlPath = Path.Combine(mdFolder, "Markdown_SharedVisualTheme.html");
            string pdfPath = Path.Combine(mdFolder, "Markdown_SharedVisualTheme.pdf");
            string docxPath = Path.Combine(mdFolder, "Markdown_SharedVisualTheme.docx");

            File.WriteAllText(mdPath, doc.ToMarkdown(), Encoding.UTF8);
            doc.SaveAsHtml(htmlPath, new MarkdownHtmlExportOptions {
                DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Shared Theme Report" },
                Theme = theme,
                ThemeToggle = true,
                IncludeAnchorLinks = true,
                BackToTopLinks = true
            });
            doc.SaveAsPdf(pdfPath, new MarkdownPdfExportOptions {
                Theme = theme
            });

            using var word = doc.ToWord(new MarkdownWordExportOptions {
                Theme = theme,
                FontFamily = "Aptos"
            });
            word.SaveCopy(docxPath);
            if (openWord) word.OpenInApplication(docxPath);

            Console.WriteLine($"✓ Markdown: {mdPath}");
            Console.WriteLine($"✓ HTML:     {htmlPath}");
            Console.WriteLine($"✓ PDF:      {pdfPath}");
            Console.WriteLine($"✓ Word:     {docxPath}");
        }
    }
}
