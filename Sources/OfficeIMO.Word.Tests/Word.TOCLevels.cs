using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_TableOfContentsLevelsCanBeConfigured() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOCLevels.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var toc = document.AddTableOfContents(minLevel: 1, maxLevel: 5);

                document.AddParagraph("Heading 1").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Heading 2").Style(WordParagraphStyles.Heading2);
                document.AddParagraph("Heading 3").Style(WordParagraphStyles.Heading3);
                document.AddParagraph("Heading 4").Style(WordParagraphStyles.Heading4);
                document.AddParagraph("Heading 5").Style(WordParagraphStyles.Heading5);

                var instruction = toc.Xml()
                    .Descendants<SimpleField>()
                    .Select(field => field.Instruction?.Value ?? field.Instruction)
                    .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));

                Assert.NotNull(instruction);
                Assert.Contains("\\o \"1-5\"", instruction);

                document.Save();
            }
        }

        [Fact]
        public void Test_TableOfContentsLevelsUpdateComplexFields() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithTOCLevelsComplex.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var toc = document.AddTableOfContents();

                toc.Edit(sdt => {
                    var simpleField = sdt.Descendants<SimpleField>().First();
                    var instructionText = simpleField.Instruction?.Value ?? simpleField.Instruction;
                    instructionText ??= " TOC \\o \"1-3\" \\h \\z \\u ";
                    var paragraph = simpleField.Ancestors<Paragraph>().First();

                    // Simulate Word converting the TOC into a complex field.
                    simpleField.Remove();
                    paragraph.Append(
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                        new Run(new FieldCode { Text = instructionText }),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                        new Run(new Text("No table of contents entries found.")),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
                });

                toc.Levels(1, 5);

                var fieldCodeText = toc.Xml()
                    .Descendants<FieldCode>()
                    .Select(code => code.Text)
                    .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));

                Assert.NotNull(fieldCodeText);
                Assert.Contains("\\o \"1-5\"", fieldCodeText);

                document.Save();
            }
        }
    }
}
