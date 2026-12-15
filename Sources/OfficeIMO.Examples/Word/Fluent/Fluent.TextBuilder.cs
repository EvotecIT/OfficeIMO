using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word
{
    internal static partial class FluentDocument
    {
        public static void Example_FluentTextBuilder(string folderPath, bool openWord)
        {
            Console.WriteLine("[*] Creating document with fluent text");
            string filePath = Path.Combine(folderPath, "FluentTextBuilder.docx");
            using (WordDocument document = WordDocument.Create(filePath))
            {
                {
                    var paragraph1 = document.AddParagraph();
                    paragraph1 = paragraph1.AddText("Hello");
                    paragraph1 = paragraph1.AddText(" World");
                    paragraph1.Bold();
                    paragraph1.Italic();
                    paragraph1.Color(OfficeColor.Parse("#ff0000"));
                    paragraph1 = paragraph1.AddText(" Formatting");
                    paragraph1.UnderlineStyle(OfficeTextDecorationStyle.Single);
                    paragraph1.Highlight(WordHighlightColor.Yellow);
                    paragraph1.FontSize(global::OfficeIMO.OfficeLength.Points(18));
                    paragraph1.FontFamily("Arial");
                    paragraph1.Capitalization(OfficeCapitalization.SmallCaps);
                    paragraph1.Strikethrough();
                    document.Save();
                }
            }

            if (openWord)
                ExampleFileLauncher.Open(filePath);
        }
    }
}