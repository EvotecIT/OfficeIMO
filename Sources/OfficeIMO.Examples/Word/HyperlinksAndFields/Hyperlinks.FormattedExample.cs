using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {

        internal static void Example_FormattedHyperlinks(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with formatted hyperlinks");
            string filePath = Path.Combine(folderPath, "FormattedHyperlinks.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Search using ");
                var google = paragraph.AddHyperlink("Google", new Uri("https://google.com"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                google.Bold = true;
                var reference = Guard.NotNull(google.Hyperlink, "Expected the Google hyperlink to be created.");

                reference.InsertFormattedHyperlinkAfter("Bing", new Uri("https://bing.com"));

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}

