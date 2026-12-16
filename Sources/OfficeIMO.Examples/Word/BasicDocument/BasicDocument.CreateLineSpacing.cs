using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class BasicDocument {
        public static void Example_BasicWordWithLineSpacing(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with margins");
            string filePath = System.IO.Path.Combine(folderPath, "DocumentWithLineSpacing.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var par00 = document.AddParagraph("My text");
                par00.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                par00.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;

                var par01 = document.AddParagraph("My declaration");
                par01.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                par01.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;

                var par02 = document.AddParagraph("My declaration");
                par02.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(360) * 635)));

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
