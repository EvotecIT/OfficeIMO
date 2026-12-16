using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {

        internal static void Example_FormattedHyperlinksAdvanced(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with advanced formatted hyperlinks");
            string filePath = Path.Combine(folderPath, "FormattedHyperlinksAdvanced.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var defaultHeader = document.PageSetup.Header;
                var defaultFooter = document.PageSetup.Footer;

                var paragraph = document.AddParagraph("Visit ");
                var google = paragraph.AddHyperlink("Google", new Uri("https://google.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                google.Bold = true;
                var baseLink = Guard.NotNull(google.Hyperlink, "Expected the hyperlink to be created for Google link.");

                baseLink.InsertFormattedHyperlinkBefore("Bing", new Uri("https://bing.com"));
                var duplicate = WordHyperlink.DuplicateHyperlink(baseLink);
                duplicate.Text = "Google Copy";

                var yahoo = baseLink.InsertFormattedHyperlinkAfter("Yahoo", new Uri("https://yahoo.com"));
                yahoo.CopyFormattingFrom(baseLink);

                var headerPara = defaultHeader.AddParagraph("Search with ");
                var duck = headerPara.AddHyperlink("DuckDuckGo", new Uri("https://duckduckgo.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                var duckLink = Guard.NotNull(duck.Hyperlink, "Expected DuckDuckGo hyperlink to be created.");
                duckLink.InsertFormattedHyperlinkAfter("Startpage", new Uri("https://startpage.com"));

                var footerPara = defaultFooter.AddParagraph("Code on ");
                var gitHub = footerPara.AddHyperlink("GitHub", new Uri("https://github.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                var gitHubLink = Guard.NotNull(gitHub.Hyperlink, "Expected GitHub hyperlink to be created.");
                gitHubLink.InsertFormattedHyperlinkBefore("GitLab", new Uri("https://gitlab.com"));

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
