using System.Text;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {

        internal static void Example_BasicWordWithHyperlinksInTables(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with hyperlinks");
            string filePath = System.IO.Path.Combine(folderPath, "BasicDocumentHyperlinksInTables.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test 1");

                document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below", "TestBookmark", new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is link to bookmark below shown within Tooltip" });
                Console.WriteLine(document.Hyperlinks.Count);
                Console.WriteLine(document.Sections[0].ParagraphsHyperlinks.Count);
                Console.WriteLine(document.ParagraphsHyperlinks.Count);
                Console.WriteLine(document.Sections[0].Hyperlinks.Count);
                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });

                document.AddTable(3, 3);

                document.Tables[0].Rows[0].Cells[0].Paragraphs[0].AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });

                Console.WriteLine(document.Tables[0].Rows[0].Cells[0].Paragraphs[1].IsHyperlink);

                Console.WriteLine(document.Hyperlinks.Count);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
