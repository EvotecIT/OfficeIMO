using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word
{
    internal static partial class TextExamples
    {
        internal static void Example_RunFormatting(string folderPath, bool openWord)
        {
            Console.WriteLine("[*] Creating document with run-level formatting");
            string filePath = Path.Combine(folderPath, "TextRunFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath))
            {
                {
                    var paragraph1 = document.AddParagraph();
                    paragraph1 = paragraph1.AddText("Outline ");
                    paragraph1.Outline();
                    paragraph1 = paragraph1.AddText("Shadow ");
                    paragraph1.Shadow();
                    paragraph1 = paragraph1.AddText("Emboss ");
                    paragraph1.Emboss();
                    paragraph1 = paragraph1.AddText("SmallCaps ");
                    paragraph1.SmallCaps();
                    paragraph1 = paragraph1.AddText("Combined");
                    paragraph1.Outline();
                    paragraph1.Shadow();
                    paragraph1.Emboss();
                    paragraph1.SmallCaps();
                    document.Save();
                }
            }

            if (openWord)
                ExampleFileLauncher.Open(filePath);
        }
    }
}