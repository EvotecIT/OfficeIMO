using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word;

internal static partial class Protect {

    internal static void Example_ReadOnlyRecommended(string folderPath, bool openWord) {
        Console.WriteLine("[*] Creating document with 'Read-Only Recommended' (suggestion, not enforced)");
        string filePath = System.IO.Path.Combine(folderPath, "Basic Document with read-only recommended.docx");
        using (WordDocument document = WordDocument.Create(filePath)) {
            var paragraph = document.AddParagraph("Basic paragraph - Page 4");
            paragraph.ParagraphAlignment = WordParagraphAlignment.Center;
            paragraph.Color = OfficeIMO.OfficeColor.Blue;
            paragraph.AddText(" This is continuation in the same line");

            Console.WriteLine("ReadOnlyRecommended: " + document.Settings.ReadOnlyRecommended);

            document.Settings.ReadOnlyRecommended = true;

            Console.WriteLine("ReadOnlyRecommended: " + document.Settings.ReadOnlyRecommended);

            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
