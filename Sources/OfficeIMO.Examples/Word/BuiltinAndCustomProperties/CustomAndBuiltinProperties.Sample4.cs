using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal partial class CustomAndBuiltinProperties {
        /// <summary>
        /// Reads the custom properties of a document in memory.
        /// </summary>
        public static void Example_InspectPropertiesInMemory() {
            Console.WriteLine("[*] Reading custom properties without saving");
            using (WordDocument document = WordDocument.Create()) {
                var paragraph = document.AddParagraph("Basic paragraph - Page 4");
                paragraph.Alignment = WordParagraphAlignment.Center;

                document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(DateTime.Today));
                document.CustomProperties.Set("MyName", new OfficeCustomProperty("Some text"));
                document.CustomProperties.Set("IsTodayGreatDay", new OfficeCustomProperty(true));

                Console.WriteLine("+ Custom properties: " + document.CustomProperties.Count);
                Console.WriteLine("++ TestProperty: " + document.CustomProperties["TestProperty"].Value);
                Console.WriteLine("++ MyName: " + document.CustomProperties["MyName"].Value);
                Console.WriteLine("++ IsTodayGreatDay: " + document.CustomProperties["IsTodayGreatDay"].Value);
                Console.WriteLine("++ Count: " + document.CustomProperties.Count);


            }
        }
    }
}
