using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown05_ThemesGallery {
        private static (string mdPath, string htmlPath) Paths(string folderPath, string name) {
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string mdPath = Path.Combine(mdFolder, name + ".md");
            string htmlPath = Path.ChangeExtension(mdPath, ".html");
            return (mdPath, htmlPath);
        }

        private static MarkdownDocument BaseDoc() {
            var markdown = MarkdownDocument.Create();
            markdown.AddHeading("Theme Gallery", 1);
            markdown.AddTableOfContents(new MarkdownTocOptions { MinLevel = 2, Layout = MarkdownTocLayout.Panel, Title = "Contents", PlaceAtTop = true });
            markdown.AddParagraph("Quick visual check of built-in HtmlStyle presets and a custom theme.");
            markdown.AddHeading("Links & Inline Code", 2);
            markdown.AddParagraph(p => p.Text("See ").Link("GitHub", "https://github.com/EvotecIT/OfficeIMO").Text(" and ").Code("inline code").Text("."));
            markdown.AddHeading("List", 2);
            markdown.AddList(ul => ul.Item("First").Item("Second").Item("Third"));
            markdown.AddHeading("Zebra Table", 2);
            markdown.AddTable(t => t.Headers("Col A","Col B").Row("A1","B1").Row("A2","B2").Row("A3","B3"));
            markdown.AddHeading("Callout", 2);
            markdown.AddCallout("info", "Heads up", "This callout left edge and background reflect the theme accent.");
            markdown.AddHeading("Code Block", 2);
            markdown.AddCode("csharp", "Console.WriteLine(\"Hello\");");
            return markdown;
        }

        public static void Example_Themes(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: Themes Gallery");
            var baseDoc = BaseDoc();

            // Clean (light)
            var (md1, html1) = Paths(folderPath, "Markdown_Theme_Clean");
            File.WriteAllText(md1, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html1, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Clean" }, Style = OfficeHtmlStyle.Clean, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true }), Encoding.UTF8);

            // Word (document-centric)
            var (md1b, html1b) = Paths(folderPath, "Markdown_Theme_Word");
            File.WriteAllText(md1b, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html1b, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Word" }, Style = OfficeHtmlStyle.WordLike, ThemeToggle = false, IncludeAnchorLinks = true, BackToTopLinks = true }), Encoding.UTF8);

            // GitHub Light (static) — theme toggle off to avoid confusion
            var (md2, html2) = Paths(folderPath, "Markdown_Theme_GithubLight");
            File.WriteAllText(md2, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html2, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: GitHub Light" }, Style = OfficeHtmlStyle.GitHubLight, ThemeToggle = false, IncludeAnchorLinks = true, BackToTopLinks = true }), Encoding.UTF8);

            // GitHub Dark (static) — theme toggle off to avoid confusion
            var (md3, html3) = Paths(folderPath, "Markdown_Theme_GithubDark");
            File.WriteAllText(md3, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html3, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: GitHub Dark" }, Style = OfficeHtmlStyle.GitHubDark, ThemeToggle = false, IncludeAnchorLinks = true, BackToTopLinks = true }), Encoding.UTF8);

            // GitHub Auto
            var (md4, html4) = Paths(folderPath, "Markdown_Theme_GithubAuto");
            File.WriteAllText(md4, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html4, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: GitHub Auto" }, Style = OfficeHtmlStyle.GitHubLike, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true }), Encoding.UTF8);

            // Shared Indigo accents (toggle enabled)
            var (md5, html5) = Paths(folderPath, "Markdown_Theme_Indigo");
            var indigo = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Indigo);
            File.WriteAllText(md5, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html5, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Indigo" }, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true, Theme = indigo }), Encoding.UTF8);

            // Shared Blue accents
            var (md6, html6) = Paths(folderPath, "Markdown_Theme_Blue");
            var blue = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Blue);
            File.WriteAllText(md6, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html6, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Blue" }, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true, Theme = blue }), Encoding.UTF8);

            // Shared Emerald accents
            var (md7, html7) = Paths(folderPath, "Markdown_Theme_Emerald");
            var emerald = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Emerald);
            File.WriteAllText(md7, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html7, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Emerald" }, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true, Theme = emerald }), Encoding.UTF8);

            // Shared Rose accents
            var (md8, html8) = Paths(folderPath, "Markdown_Theme_Rose");
            var rose = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Rose);
            File.WriteAllText(md8, baseDoc.ToMarkdown(), Encoding.UTF8);
            File.WriteAllText(html8, baseDoc.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Theme: Rose" }, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true, Theme = rose }), Encoding.UTF8);

            Console.WriteLine($"✓ HTML (Clean):        {html1}");
            Console.WriteLine($"✓ HTML (Word):        {html1b}");
            Console.WriteLine($"✓ HTML (GitHubLight):  {html2}");
            Console.WriteLine($"✓ HTML (GitHubDark):   {html3}");
            Console.WriteLine($"✓ HTML (GitHubAuto):   {html4}");
            Console.WriteLine($"✓ HTML (Indigo):       {html5}");
            Console.WriteLine($"✓ HTML (Blue):         {html6}");
            Console.WriteLine($"✓ HTML (Emerald):      {html7}");
            Console.WriteLine($"✓ HTML (Rose):         {html8}");
        }
    }
}
