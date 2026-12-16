using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class BasicDocument {
        public static void Example_BasicLoadHamlet(string templatesPath, string folderPath, bool openWord) {
            Console.WriteLine("[*] Loading Hamlet Document");
            string filePath = System.IO.Path.Combine(templatesPath, "Hamlet.docx");

            using (WordDocument document = WordDocument.Load(filePath)) {
                Console.WriteLine($"Footnotes position: {document.FootnoteSettings.Position}");
                Console.WriteLine($"Endnotes position: {document.EndnoteSettings.Position}");
                Console.WriteLine($"Footnotes start: {document.FootnoteSettings.StartNumber}");
                Console.WriteLine($"Endnotes restart: {document.EndnoteSettings.NumberingRestart}");

                document.FootnoteSettings.Position = WordFootnotePosition.PageBottom;
                document.FootnoteSettings.NumberingRestart = WordNoteNumberRestart.EachSection;
                document.FootnoteSettings.StartNumber = 1;
                document.EndnoteSettings.Position = WordEndnotePosition.SectionEnd;
                document.EndnoteSettings.NumberingRestart = WordNoteNumberRestart.EachSection;
                document.EndnoteSettings.StartNumber = 1;

                Console.WriteLine("----");
                Console.WriteLine(document.Sections.Count);
                Console.WriteLine("----");
                Console.WriteLine(document.Sections[0].Paragraphs.Count);
                Console.WriteLine(document.Sections[0].Paragraphs.Count);
                Console.WriteLine(document.Sections[0].Paragraphs.Count);

                Console.WriteLine(document.Sections[0].Hyperlinks.Count);
                Console.WriteLine(document.Hyperlinks.Count);
                Console.WriteLine(document.Fields.Count);
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
