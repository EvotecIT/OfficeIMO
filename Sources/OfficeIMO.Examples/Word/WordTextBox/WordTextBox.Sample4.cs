using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class WordTextBox {
        internal static void Example_AddingTextbox4(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with some textbox");

            var filePath = System.IO.Path.Combine(folderPath, "BasicDocumentWithTextBox4.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Adding paragraph with some text");

                var textBox = document.PageSetup.Header.AddTextBox("My textbox in header");

                Console.WriteLine("Textbox (header) wraptext: " + textBox.WrapText);

                textBox.WrapText = WordTextWrapping.Square;

                Console.WriteLine("Textbox (header) wraptext: " + textBox.WrapText);

                var textBox2 = document.AddTextBox("My textbox 2 right - square", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                textBox2.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox2.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox2.VerticalPositionOffset = OfficeLength.Centimeters(6);

                Console.WriteLine("Textbox2 (body) wraptext (Square): " + textBox2.WrapText);

                var textBox3 = document.AddTextBox("My textbox 3 center - tight", new WordTextBoxOptions { Wrapping = WordTextWrapping.Tight });
                textBox3.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox3.HorizontalAlignment = WordTextBoxHorizontalAlignment.Center;
                textBox3.VerticalPositionOffset = OfficeLength.Centimeters(6);

                Console.WriteLine("Textbox3 (body) wraptext (Tight): " + textBox3.WrapText);

                var textBox4 = document.AddTextBox("My textbox 4 left - behind text", new WordTextBoxOptions { Wrapping = WordTextWrapping.BehindText });
                textBox4.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox4.HorizontalAlignment = WordTextBoxHorizontalAlignment.Left;
                textBox4.VerticalPositionOffset = OfficeLength.Centimeters(9);

                Console.WriteLine("Textbox4 (body) wraptext (BehindText): " + textBox4.WrapText);

                var textBox5 = document.AddTextBox("My textbox 5 right - in front of text", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                textBox5.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox5.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox5.VerticalPositionOffset = OfficeLength.Centimeters(9);

                Console.WriteLine("Textbox5 (body) wraptext (InFrontOfText): " + textBox5.WrapText);

                var textBox6 = document.AddTextBox("My textbox 6 left - top and bottom", new WordTextBoxOptions { Wrapping = WordTextWrapping.TopAndBottom });
                textBox6.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox6.HorizontalAlignment = WordTextBoxHorizontalAlignment.Left;
                textBox6.VerticalPositionOffset = OfficeLength.Centimeters(12);

                Console.WriteLine("Textbox6 (body) wraptext (TopAndBottom): " + textBox6.WrapText);

                var textBox7 = document.AddTextBox("My textbox 7 right - through", new WordTextBoxOptions { Wrapping = WordTextWrapping.Through });
                textBox7.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox7.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox7.VerticalPositionOffset = OfficeLength.Centimeters(12);

                Console.WriteLine("Textbox7 (body) wraptext (Through): " + textBox7.WrapText);

                document.AddPageBreak();

                document.Sections[0].AddTextBox("My textbox 8 center - Square", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.Sections[0].TextBoxes[0].HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Margin;
                document.Sections[0].TextBoxes[0].VerticalPositionOffset = OfficeLength.Centimeters(10);

                //document.AddPageBreak();

                document.AddSection();

                var wordTextbox = document.Sections[1].AddTextBox("My textbox 9 center - Square", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                wordTextbox.VerticalPositionOffset = OfficeLength.Centimeters(10);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
