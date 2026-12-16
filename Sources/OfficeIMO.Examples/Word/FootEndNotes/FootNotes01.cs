using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Footnotes {
        internal static void Example_DocumentWithFootNotes(string folderPath, bool openWord) {
            Console.WriteLine("[*] Opening Document with foot notes");
            var filePath = System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "Templates", "DocumentWithFootNotes.docx");

            using (WordDocument document = WordDocument.Load(filePath)) {
                var fileTarget = System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "Documents", "Document with FootNotes01.docx");

                Console.WriteLine("Endnotes count " + document.Endnotes.Count);
                Console.WriteLine("Endnotes Section count " + document.Sections[0].Endnotes.Count);

                Console.WriteLine("Footnotes count " + document.Footnotes.Count);
                Console.WriteLine("Footnotes Section count " + document.Sections[0].Footnotes.Count);

                document.Save(fileTarget);
                if (openWord) document.OpenInApplication(fileTarget);
            }
        }

        internal static void Example_DocumentWithFootNotesEmpty(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with footnotes/end notes");
            string filePath = System.IO.Path.Combine(folderPath, "Document with FootNotes02.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Basic paragraph");
                paragraph.Alignment = OfficeAlignment.Center;

                document.AddParagraph("This is my text").AddFootnote("This is a footnote to my text").Paragraph
                    .AddText(" continuing").AddFootnote("2nd footnote!");

                Console.WriteLine("Endnotes count " + document.Endnotes.Count);
                Console.WriteLine("Endnotes Section count " + document.Sections[0].Endnotes.Count);

                Console.WriteLine("Footnotes count " + document.Footnotes.Count);
                Console.WriteLine("Footnotes Section count " + document.Sections[0].Footnotes.Count);


                var lastFootNoteParagraph = document.AddParagraph("Another paragraph").AddFootnote("more footnotes!").Paragraph
                    .AddText(" more within paragraph").AddFootnote("4th footnote!").Paragraph;

                Console.WriteLine("Is paragraph foot note: " + lastFootNoteParagraph.IsFootnote);

                var footNote = Guard.NotNull(lastFootNoteParagraph.Footnote, "Footnote should be created on the paragraph.");
                var footNoteParagraphs = Guard.NotNull(footNote.Paragraphs, "Footnote should expose paragraph content.");

                var parentParagraph = Guard.NotNull(footNote.ParentParagraph, "Footnote should expose its parent paragraph.");
                Console.WriteLine("Text with attached footnote: " + parentParagraph.Text);
                Console.WriteLine("Paragraphs within footnote: " + footNoteParagraphs.Count);
                if (footNoteParagraphs.Count > 1) {
                    var secondParagraph = footNoteParagraphs[1];
                    Console.WriteLine("What's the text: " + secondParagraph.Text);
                    // lets make bold that footnote
                    secondParagraph.Bold = true;
                }

                document.AddParagraph("Testing endnote - 1").AddEndnote("Test end note 1");

                document.AddParagraph("Test 1");

                document.AddSection();

                document.AddParagraph("Testing endnote - 2").AddEndnote("Test end note 2");

                Console.WriteLine("Endnotes count " + document.Endnotes.Count);
                Console.WriteLine("Endnotes Section count " + document.Sections[0].Endnotes.Count);

                Console.WriteLine("Footnotes count " + document.Footnotes.Count);
                Console.WriteLine("Footnotes Section count " + document.Sections[0].Footnotes.Count);


                document.AddParagraph("Another paragraph 1").AddFootnote("more footnotes 2!");

                Console.WriteLine("Footnotes count " + document.Footnotes.Count);

                if (document.Footnotes.Count > 1) {
                    document.Footnotes[1].Remove();
                }

                document.Save();
                if (openWord) document.OpenInApplication();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                foreach (var footNote in document.Footnotes) {
                    var paragraphs = footNote.Paragraphs;
                    if (paragraphs == null) {
                        continue;
                    }

                    foreach (var paragraph1 in paragraphs) {
                        if (paragraph1.IsHyperlink) {
                            //paragraph1.Hyperlink.Text = "xxx";
                        }
                    }
                }
            }
        }


    }
}
