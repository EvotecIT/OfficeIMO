using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown04_TocLayoutsAndThemes {
        private static (string mdPath, string htmlPath) Paths(string folderPath, string name) {
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string mdPath = Path.Combine(mdFolder, name + ".md");
            string htmlPath = Path.ChangeExtension(mdPath, ".html");
            return (mdPath, htmlPath);
        }

        private static MarkdownDocument BaseDoc() {
            var markdown = MarkdownDocument.Create();
            markdown.AddHeading("OfficeIMO.Markdown — TOC Demos", 1);
            markdown.AddParagraph("Demonstrates panel and sidebar TOCs with optional ScrollSpy and themes.");
            markdown.AddHeading("Install", 2);
            markdown.AddParagraph("Installation instructions...");
            markdown.AddHeading("Usage", 2);
            markdown.AddHeading("Tables", 3);
            markdown.AddParagraph("Table helpers...");
            markdown.AddHeading("Lists", 3);
            markdown.AddParagraph("List helpers...");
            markdown.AddHeading("Advanced", 2);
            markdown.AddHeading("Prism", 3);
            markdown.AddParagraph("Code highlighting...");
            markdown.AddHeading("Assets", 3);
            markdown.AddParagraph("Online/Offline...");
            markdown.AddHeading("FAQ", 2);
            markdown.AddParagraph("Common questions...");
            markdown.AddHeading("Appendix", 2);
            markdown.AddHeading("Extra", 3);
            markdown.AddParagraph("Additional material...");
            return markdown;
        }

        public static void Example_Toc_PanelTop(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: TOC Panel (top)");
            var (mdPath, htmlPath) = Paths(folderPath, "Markdown_Toc_PanelTop");
            var md = BaseDoc();
            md.AddTableOfContents(new MarkdownTocOptions {
                Layout = MarkdownTocLayout.Panel,
                IncludeTitle = true,
                Title = "On this page",
                PlaceAtTop = true
            });
            File.WriteAllText(mdPath, md.ToMarkdown(), Encoding.UTF8);
            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "TOC Panel" }, Style = OfficeHtmlStyle.WordLike, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true });
            File.WriteAllText(htmlPath, html, Encoding.UTF8);
            Console.WriteLine($"✓ HTML: {htmlPath}");
        }

        public static void Example_Toc_SidebarLeft(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: TOC Sidebar Left (ScrollSpy, matched to right)");
            var (mdPath, htmlPath) = Paths(folderPath, "Markdown_Toc_SidebarLeft");
            var md = BaseDoc();
            md = MarkdownDocument.Create();
            md.AddTableOfContents(new MarkdownTocOptions {
                Layout = MarkdownTocLayout.SidebarLeft,
                Sticky = true,
                ScrollSpy = true,
                Chrome = MarkdownTocChrome.Outline,
                IncludeTitle = true,
                Title = "On this page",
                WidthPx = 260,
                HideOnNarrow = true,
                PlaceAtTop = true
            });
            foreach (var b in BaseDoc().Blocks) md.Add(b);
            File.WriteAllText(mdPath, md.ToMarkdown(), Encoding.UTF8);
            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "TOC Left" }, Style = OfficeHtmlStyle.WordLike, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true });
            File.WriteAllText(htmlPath, html, Encoding.UTF8);
            Console.WriteLine($"✓ HTML: {htmlPath}");
        }

        public static void Example_Toc_SidebarRight_ScrollSpy(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: TOC Sidebar Right (ScrollSpy)");
            var (mdPath, htmlPath) = Paths(folderPath, "Markdown_Toc_SidebarRight_ScrollSpy");
            var baseDoc = BaseDoc();
            var md = MarkdownDocument.Create();
            md.AddTableOfContents(new MarkdownTocOptions {
                MinLevel = 2,
                Layout = MarkdownTocLayout.SidebarRight,
                Sticky = true,
                ScrollSpy = true,
                IncludeTitle = true,
                Title = "On this page",
                PlaceAtTop = true
            });
            foreach (var b in baseDoc.Blocks) md.Add(b);
            File.WriteAllText(mdPath, md.ToMarkdown(), Encoding.UTF8);
            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "TOC Right + ScrollSpy" }, Style = OfficeHtmlStyle.WordLike, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true });
            File.WriteAllText(htmlPath, html, Encoding.UTF8);
            Console.WriteLine($"✓ HTML: {htmlPath}");
        }

        public static void Example_Toc_ScrollSpy_Long_IndigoTheme(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown: ScrollSpy Long (Indigo theme)");
            var (mdPath, htmlPath) = Paths(folderPath, "Markdown_Toc_ScrollSpy_Indigo");
            var md = MarkdownDocument.Create();
            md.AddTableOfContents(new MarkdownTocOptions {
                MinLevel = 2,
                Layout = MarkdownTocLayout.SidebarLeft,
                Sticky = true,
                ScrollSpy = true,
                IncludeTitle = true,
                Title = "On this page",
                PlaceAtTop = true
            });
            md.AddHeading("ScrollSpy Demo", 1);
            for (int i = 1; i <= 8; i++) {
                md.AddHeading($"Section {i}", 2);
                for (int j = 1; j <= 3; j++) {
                    md.AddHeading($"Subsection {i}.{j}", 3);
                    md.AddParagraph(new string('x', 1400));
                }
            }
            File.WriteAllText(mdPath, md.ToMarkdown(), Encoding.UTF8);
            var indigo = MarkdownVisualTheme.WordLike().WithColorScheme(MarkdownColorSchemeKind.Indigo);
            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "ScrollSpy Indigo" }, ThemeToggle = true, IncludeAnchorLinks = true, BackToTopLinks = true, Theme = indigo });
            File.WriteAllText(htmlPath, html, Encoding.UTF8);
            Console.WriteLine($"✓ HTML: {htmlPath}");
        }
    }
}
