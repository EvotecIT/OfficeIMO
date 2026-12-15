using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown03_Anchors_Theme {
        public static void Example_AnchorsAndTheme(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: Anchors, Back-to-Top, Theme Toggle");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string mdPath = Path.Combine(mdFolder, "AnchorsAndTheme.md");
            string htmlPath = Path.ChangeExtension(mdPath, ".html");

            var md = MarkdownDocument.Create()
                .FrontMatter(new { title = "Markdown Anchors & Theme" });
            md.AddHeading("Report Title", 1);
            // Collapsible TOC at top (HTML only); avoid duplicate heading by setting IncludeTitle = false
            md.AddTableOfContents(new MarkdownTocOptions {
                    IncludeTitle = false,
                    Collapsible = true,
                    Collapsed = false,
                    PlaceAtTop = true
                });
            md.AddHeading("Intro", 2);
            md.AddParagraph(p => p
                    .Text("This paragraph demonstrates ")
                    .Bold("bold")
                    .Text(", ")
                    .Italic("italic")
                    .Text(", and ")
                    .Underline("underlined")
                    .Text(" text. Here's a ")
                    .Link("link", "https://evotec.xyz", "Evotec")
                    .Text("."));
            md.AddHeading("Section A", 2);
            md.AddParagraph("Lorem ipsum dolor sit amet.");
            md.AddHeading("Section A.1", 3);
            md.AddParagraph("Subsection with anchor icon.");
            md.AddHeading("Section B", 2);
            md.AddParagraph("Another section.");
            md.AddHeading("Section B.1", 3);
            md.AddParagraph("Try the theme toggle in the top-right.");
            md.AddHeading("Links in Tables", 3);
            md.AddTable(t => t
                    .Headers("Name","URL")
                    .Row("OfficeIMO", "[GitHub](https://github.com/EvotecIT/OfficeIMO)")
                    .Row("DomainDetective", "[Docs](https://evotec.xyz/hub/)"));

            File.WriteAllText(mdPath, md.ToMarkdown(), Encoding.UTF8);

            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Markdown Anchors & Theme" },
                Style = OfficeHtmlStyle.WordLike,
                ShowAnchorIcons = true,
                AnchorIcon = "🔗",
                CopyHeadingLinkOnClick = true,
                BackToTopLinks = true,
                BackToTopMinLevel = 2,
                BackToTopText = "Back to top",
                ThemeToggle = true
            });
            File.WriteAllText(htmlPath, html, Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {mdPath}");
            Console.WriteLine($"✓ HTML saved:     {htmlPath}");
        }
    }
}
