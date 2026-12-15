using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class PageNumbers {
        internal static void Example_PageNumbers5(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with section page numbers");
            string filePath = System.IO.Path.Combine(folderPath, "Document with PageNumbers5.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var defaultFooter = document.PageSetup.Footer;

                var firstFooter = defaultFooter.AddParagraph();
                firstFooter.Alignment = OfficeAlignment.Right;
                firstFooter.AddText("Page ");
                firstFooter.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Separator = " of " });

                document.AddParagraph("Section 1");

                var section = document.AddSection();
                section.AddPageNumbering(1);
                section.AddParagraph("Section 2");

                var secondFooter = defaultFooter.AddParagraph();
                secondFooter.Alignment = OfficeAlignment.Right;
                secondFooter.AddText("Page ");
                secondFooter.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Separator = " of " });

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
