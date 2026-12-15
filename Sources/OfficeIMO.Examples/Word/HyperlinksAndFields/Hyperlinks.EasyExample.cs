using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Hyperlinks {

        public static void EasyExample(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with Hyperlink");
            string filePath = System.IO.Path.Combine(folderPath, "Basic Document with Hyperlink.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var para = document.AddHyperlink("Test", new Uri("https://evotec.xyz")).Paragraph;
                var para1 = document.AddHyperlink("Test", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true }).Paragraph;

                document.Save();
                if (openWord) document.OpenInApplication();

                Console.WriteLine("Paragraph count: " + document.Paragraphs.Count);
            }
        }
    }
}
