using System.Text;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal partial class CustomAndBuiltinProperties {
        /// <summary>
        /// Creates a document with custom properties.
        /// </summary>
        /// <param name="folderPath">Destination folder for the document.</param>
        public static void Example_SaveDocumentWithProperties(string folderPath) {
            Console.WriteLine("[*] Creating a document with custom properties");
            string filePath = System.IO.Path.Combine(folderPath, "Basic Document with Custom Properties.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Basic paragraph - Page 4");
                paragraph.ParagraphAlignment = WordParagraphAlignment.Center;

                document.CustomProperties.Add("TestProperty", new WordCustomProperty { Value = DateTime.Today });
                document.CustomProperties.Add("MyName", new WordCustomProperty("Some text"));
                document.CustomProperties.Add("IsTodayGreatDay", new WordCustomProperty(true));

                Console.WriteLine("+ Custom properties: " + document.CustomProperties.Count);
                Console.WriteLine("++ TestProperty: " + document.CustomProperties["TestProperty"].Value);
                Console.WriteLine("++ MyName: " + document.CustomProperties["MyName"].Value);
                Console.WriteLine("++ IsTodayGreatDay: " + document.CustomProperties["IsTodayGreatDay"].Value);
                Console.WriteLine("++ Count: " + document.CustomProperties.Keys.Count());

                document.Save();
            }
        }


    }
}
