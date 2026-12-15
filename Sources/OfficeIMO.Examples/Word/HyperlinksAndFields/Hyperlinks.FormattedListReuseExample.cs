using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {
        internal static void Example_FormattedHyperlinksListReuse(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with hyperlink lists and formatting reuse");
            string filePath = Path.Combine(folderPath, "FormattedHyperlinksLists.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var firstList = document.AddList(WordListStyle.Bulleted);
                var googlePara = firstList.AddItem("").AddHyperlink("Google", new Uri("https://google.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                googlePara.Bold = true;
                var googleLink = Guard.NotNull(googlePara.Hyperlink, "Expected Google hyperlink to be created.");

                var bingPara = firstList.AddItem("").AddHyperlink("Bing", new Uri("https://bing.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                bingPara.Italic = true;
                var bingLink = Guard.NotNull(bingPara.Hyperlink, "Expected Bing hyperlink to be created.");

                var yahooPara = firstList.AddItem("").AddHyperlink("Yahoo", new Uri("https://yahoo.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                yahooPara.Color = Color.Purple;
                var yahooLink = Guard.NotNull(yahooPara.Hyperlink, "Expected Yahoo hyperlink to be created.");

                document.AddParagraph("Some paragraph separating the lists.");
                document.AddParagraph("Another paragraph.");

                var secondList = document.AddList(WordListStyle.Bulleted);
                var duckLink = Guard.NotNull(secondList.AddItem("").AddHyperlink("DuckDuckGo", new Uri("https://duckduckgo.com")).Paragraph
                    .Hyperlink, "Expected DuckDuckGo hyperlink to be created.");
                duckLink.CopyFormattingFrom(googleLink);

                var startPageLink = Guard.NotNull(secondList.AddItem("").AddHyperlink("Startpage", new Uri("https://startpage.com")).Paragraph
                    .Hyperlink, "Expected Startpage hyperlink to be created.");
                startPageLink.CopyFormattingFrom(bingLink);

                var gitHubLink = Guard.NotNull(secondList.AddItem("").AddHyperlink("GitHub", new Uri("https://github.com")).Paragraph
                    .Hyperlink, "Expected GitHub hyperlink to be created.");
                gitHubLink.CopyFormattingFrom(yahooLink);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
