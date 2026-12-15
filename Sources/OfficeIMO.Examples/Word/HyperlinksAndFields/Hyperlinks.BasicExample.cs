using System.Text;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {

        internal static void Example_BasicWordWithHyperlinks(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with hyperlinks");
            string filePath = System.IO.Path.Combine(folderPath, "BasicDocumentHyperlinks.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test 1");

                document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below", "TestBookmark", new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is link to bookmark below shown within Tooltip" });
                Console.WriteLine(document.Hyperlinks.Count);
                Console.WriteLine(document.Sections[0].ParagraphsHyperlinks.Count);
                Console.WriteLine(document.ParagraphsHyperlinks.Count);
                Console.WriteLine(document.Sections[0].Hyperlinks.Count);
                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });

                // this hyperlink will be styled with defaults, but then changed a bit
                var test = document.AddParagraph("Test Email Address ").AddHyperlink("Przemysław Klys", new Uri("mailto:kontakt@evotec.pl?subject=Test Subject"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                test.Bold = true;
                test.Italic = true;
                test.UnderlineStyle = OfficeTextDecorationStyle.Dashed;
                test.Color = Color.Green;

                // this hyperlink will have no style at all
                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.xyz"));

                // lets style next hyperlink with orange color and make it 20 in size
                var anotherHyperlink = document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.pl")).Paragraph;
                anotherHyperlink.Color = Color.Orange;
                anotherHyperlink.FontSize = global::OfficeIMO.OfficeLength.Points(20);

                //document.Hyperlinks.Last().Remove();

                document.AddParagraph("Test 2").AddBookmark("TestBookmark");
                document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below", "TestBookmark", new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is link to bookmark below shown within Tooltip" });

                document.Hyperlinks.Last().Uri = new Uri("https://evotec.pl");
                document.Hyperlinks.Last().Anchor = "";

                Console.WriteLine(document.Hyperlinks.Count);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
