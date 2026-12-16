using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class AdvancedDocument {
        /// <summary>
        /// Creates an advanced document showcasing various features.
        /// </summary>
        /// <param name="folderPath">Destination folder for the document.</param>
        /// <param name="openWord">Whether to open Word after creation.</param>
        public static void Example_AdvancedWord(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating advanced document");
            string filePath = System.IO.Path.Combine(folderPath, "AdvancedDocument.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                // lets add some properties to the document
                document.Properties.Title = "Cover Page Templates";
                document.Properties.Subject = "How to use Cover Pages with TOC";
                document.ApplicationProperties.Company = "Evotec Services";

                // we force document to update fields on open, this will be used by TOC
                document.Settings.UpdateFieldsOnOpen = true;

                // lets add one of multiple added Cover Pages
                document.AddCoverPage(WordCoverPageTemplate.IonDark);

                // lets add Table of Content (1 of 2)
                document.AddTableOfContents(WordTableOfContentsStyle.Template1);

                // lets add page break
                document.AddPageBreak();

                // lets create a list that will be binded to TOC
                var wordListToc = document.AddTableOfContentList(WordListStyle.Numbered);

                var elements = document.Elements;
                Console.WriteLine("Elements count: " + elements.Count);

                wordListToc.AddItem("How to add a table to document?");

                document.AddParagraph("In the first paragraph I would like to show you how to add a table to the document using one of the 105 built-in styles:");

                // adding a table and modifying content
                var table = document.AddTable(5, 4, WordTableStyle.GridTable5DarkAccent5);
                table.Rows[3].Cells[2].Paragraphs[0].Text = "Adding text to cell";
                table.Rows[3].Cells[2].Paragraphs[0].Color = Color.Blue; ;
                table.Rows[3].Cells[3].Paragraphs[0].Text = "Different cell";

                document.AddParagraph("As you can see adding a table with some style, and adding content to it ").Bold().UnderlineStyle(OfficeTextDecorationStyle.Dotted).AddText("is not really complicated").Color(Color.OrangeRed);

                wordListToc.AddItem("How to add a list to document?");

                var paragraph = document.AddParagraph("Adding lists is similar to ading a table. Just define a list and add list items to it. ").Text("Remember that you can add anything between list items! ");
                paragraph.Color(Color.Blue).Text("For example TOC List is just another list, but defining a specific style.");

                elements = document.Elements;
                Console.WriteLine("Elements count before list: " + elements.Count);

                var list = document.AddList(WordListStyle.Bulleted);
                list.AddItem("First element of list", 0);
                list.AddItem("Second element of list", 1);

                elements = document.Elements;
                Console.WriteLine("Elements count after list: " + elements.Count);

                var paragraphWithHyperlink = document.AddHyperlink("Go to Evotec Blogs", new Uri("https://evotec.xyz"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true, Tooltip = "URL with tooltip" }).Paragraph;
                // you can also change the hyperlink text, uri later on using properties
                var hyperlink = Guard.NotNull(paragraphWithHyperlink.Hyperlink, "Hyperlink should be created when calling AddHyperlink.");
                hyperlink.Uri = new Uri("https://evotec.xyz/hub");
                paragraphWithHyperlink.Alignment = OfficeAlignment.Center;

                list.AddItem("3rd element of list, but added after hyperlink", 0);
                list.AddItem("4th element with hyperlink ").AddHyperlink("included.", new Uri("https://evotec.xyz/hub"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });

                document.AddParagraph();

                var listNumbered = document.AddList(WordListStyle.Heading1ai);
                listNumbered.AddItem("Different list number 1");
                listNumbered.AddItem("Different list number 2", 1);
                listNumbered.AddItem("Different list number 3", 1);
                listNumbered.AddItem("Different list number 4", 1);

                var section = document.AddSection();
                section.PageSetup.Orientation = OfficePageOrientation.Landscape;
                section.PageSetup.Size.PaperSize = WordPaperSize.A4;

                wordListToc.AddItem("Adding headers / footers");

                // add header text without null checks
                document.PageSetup.Header.AddParagraph("Text added to header - Default");

                var section1 = document.AddSection();
                section1.PageSetup.Orientation = OfficePageOrientation.Portrait;
                section1.PageSetup.Size.PaperSize = WordPaperSize.A5;

                wordListToc.AddItem("Adding custom properties and page numbers to document");

                document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(DateTime.Today));
                document.CustomProperties.Set("MyName", new OfficeCustomProperty("Some text"));
                document.CustomProperties.Set("IsTodayGreatDay", new OfficeCustomProperty(true));

                // add page numbers
                document.PageSetup.Footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });

                // add watermark
                document.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "Draft" });

                elements = document.Elements;
                Console.WriteLine("Elements count in the end: " + elements.Count);

                var elementsByType = document.ElementsByType;
                Console.WriteLine("ElementsByType count in the end: " + elementsByType.Count);

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
