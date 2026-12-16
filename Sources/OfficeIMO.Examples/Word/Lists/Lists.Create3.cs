using System.Text;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Lists {
        internal static void Example_BasicLists6(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with lists - Document 6");
            string filePath = System.IO.Path.Combine(folderPath, "Document with Lists6.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Basic paragraph - Page 4");
                paragraph.Alignment = OfficeAlignment.Center;

                WordList wordList = document.AddList(WordListStyle.Numbered);
                wordList.AddItem("Text 1").Capitalization(OfficeCapitalization.SmallCaps);
                wordList.AddItem("Text 2.1", 1).Color(OfficeIMO.OfficeColor.Brown);
                wordList.AddItem("Text 2.2", 1).Color(OfficeIMO.OfficeColor.Brown);
                // here we set another list element but we also change it using standard paragraph change
                paragraph = wordList.AddItem("Text 3");
                paragraph.Bold = true;
                paragraph.Italic();

                document.AddParagraph("This is second list").Color(OfficeIMO.OfficeColor.OrangeRed).UnderlineStyle(OfficeTextDecorationStyle.Double);

                WordList wordList1 = document.AddList(WordListStyle.HeadingIA1);
                wordList1.AddItem("Temp 1").Capitalization(OfficeCapitalization.SmallCaps);
                wordList1.AddItem("Temp 2.1", 1).Color(OfficeIMO.OfficeColor.Brown);
                wordList1.AddItem("Temp 2.2", 1).Color(OfficeIMO.OfficeColor.Brown);
                wordList1.AddItem("Temp 2.3", 1).Color(OfficeIMO.OfficeColor.Brown);
                wordList1.AddItem("Temp 2.3.4", 2).Color(OfficeIMO.OfficeColor.Brown).Remove();
                wordList1.ListItems[1].Remove();
                wordList1.AddItem("Temp 3");

                document.Lists[0].AddItem("Added 2.3.5", 3).Color(OfficeIMO.OfficeColor.DimGray);


                Console.WriteLine("Lists count - before adding section: " + document.Lists.Count);

                var section = document.AddSection();
                section.PageSetup.Size.Orientation = OfficePageOrientation.Landscape;

                Console.WriteLine(document.Sections[0].PageSetup.Size.Orientation);
                Console.WriteLine(document.Sections[1].PageSetup.Size.Orientation);

                WordList wordList2 = document.AddList(WordListStyle.Numbered);
                wordList2.AddItem("Section 1").Capitalization(OfficeCapitalization.SmallCaps);
                wordList2.AddItem("Section 2.1", 1).Color(OfficeIMO.OfficeColor.Brown);
                wordList2.AddItem("Section 2.2", 1).Color(OfficeIMO.OfficeColor.Brown);

                Console.WriteLine("Lists count - after adding section and 1 list: " + document.Lists.Count);
                Console.WriteLine("Lists count - section 0: " + document.Sections[0].Lists.Count);
                Console.WriteLine("Lists count - section 1: " + document.Sections[1].Lists.Count);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
