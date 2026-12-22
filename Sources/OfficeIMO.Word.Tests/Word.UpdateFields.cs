using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_UpdateFieldsUpdatesPageNumbers() {
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFields.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Page 1").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
                document.AddPageBreak();
                document.AddParagraph("Page 2");
                document.AddTableOfContents();
                document.UpdateFields();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Contains("1", document.Fields.First(f => f.FieldType == WordFieldType.Page).Text);
                Assert.True(document.Settings.UpdateFieldsOnOpen);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_UpdateFieldsWithoutToc() {
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFieldsNoToc.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Page 1").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
                document.AddPageBreak();
                document.AddParagraph("Page 2").AddPageNumber();
                document.AddPageBreak();
                document.AddParagraph("Page 3");
                document.UpdateFields();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var pages = document.Fields.Where(f => f.FieldType == WordFieldType.Page).Select(f => f.Text).ToList();
                Assert.Equal(2, pages.Count);
                Assert.Contains("1", pages);
                Assert.Contains("2", pages);
                string total = document.Fields.First(f => f.FieldType == WordFieldType.NumPages).Text;
                Assert.Equal("3", total);
                Assert.False(document.Settings.UpdateFieldsOnOpen);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        // The section after a break starts as the next w:sectPr says, not as the w:sectPr that ends the section before it.
        [Theory]
        [InlineData("continuous", null, "2")]
        [InlineData(null, "continuous", "1")]
        [InlineData("continuous", "nextPage", "2")]
        [InlineData(null, "nextColumn", "1")]
        public void Test_UpdateFieldsTakesSectionBreakPagesFromTheFollowingSection(
            string? endingSectionType, string? followingSectionType, string expectedPage) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First section");
            AddSectionBreakParagraph(document, endingSectionType);
            document.AddParagraph("Page: ").AddField(WordFieldType.Page);
            document.AddParagraph("Pages: ").AddField(WordFieldType.NumPages);
            SetFinalSectionType(document, followingSectionType);

            WordFieldUpdateReport report = document.UpdateFields();

            Assert.Equal(expectedPage, Assert.Single(report.Results, _ => _.FieldType == WordFieldType.Page).ResultText);
            Assert.Equal(expectedPage, Assert.Single(report.Results, _ => _.FieldType == WordFieldType.NumPages).ResultText);
        }

        [Fact]
        public void Test_UpdateFieldsPreservesSettingWhenTocPresent() {
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFieldsToc.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Page 1").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
                document.AddPageBreak();
                document.AddParagraph("Page 2");
                document.AddTableOfContents();
                document.UpdateFields();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.UpdateFieldsOnOpen);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        private static SimpleField BuildSimpleField(string instruction, string resultText) {
            return new SimpleField(
                new Run(
                    new Text(resultText) { Space = SpaceProcessingModeValues.Preserve })) {
                Instruction = instruction
            };
        }
    }
}
