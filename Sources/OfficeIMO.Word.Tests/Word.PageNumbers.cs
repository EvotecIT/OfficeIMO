using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains page numbering tests.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_AddingPageNumberToParagraph() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberParagraph.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var table = footer.AddTable(1, 2);
                table.Rows[0].Cells[0].AddParagraph("Footer");
                var para = table.Rows[0].Cells[1].AddParagraph();
                para.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.NotNull(document.ParagraphsFields);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_PageNumberSettings() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberSettings.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.Sections[0].AddPageNumbering(2, WordNumberFormat.LowerRoman);
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                footer.AddParagraph().AddPageNumber();
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var section = document.Sections[0];
                var pageNumberType = WordPartXml.SectionProperties(section).GetFirstChild<PageNumberType>();
                Assert.NotNull(pageNumberType);
                var format = pageNumberType.Format;
                Assert.NotNull(format);
                Assert.Equal(NumberFormatValues.LowerRoman, format.Value);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_PageNumberSeparator() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberSeparator.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var para = footer.AddParagraph();
                para.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Separator = " / " });
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_PageNumberStylesAreValid() {
            foreach (WordPageNumberStyle style in Enum.GetValues(typeof(WordPageNumberStyle))) {
                string filePath = Path.Combine(_directoryWithFiles, $"PageNumberStyle_{style}.docx");
                using (WordDocument document = WordDocument.Create(filePath)) {
                    _ = document.PageSetup.Header;
                    var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                    header.AddPageNumber(new WordPageNumberOptions { Style = style });
                    document.Save();
                }

                using (WordDocument document = WordDocument.Load(filePath)) {
                    var errors = document.ValidateDocument();
                    errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue").ToList();
                    Assert.True(errors.Count == 0, $"Style {style} errors: {FormatValidationErrors(errors)}");
                }
            }
        }

        [Fact]
        public void Test_PageNumberWithCustomText() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberCustomText.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var pageNumber = header.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });
                pageNumber.AppendText(" custom");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.NotNull(WordPartXml.MainPart(document));
                string text = WordPartXml.Headers(document).First().InnerText;
                Assert.Contains("custom", text);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_PageNumberWithTotalPages() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberTotalPages.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var pageNumber = footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });
                pageNumber.AppendText(" of ");
                pageNumber.Paragraph.AddField(WordFieldType.NumPages);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.NotNull(WordPartXml.MainPart(document));
                string text = WordPartXml.Footers(document).First().InnerText;
                Assert.Contains(" of ", text);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }
      
        [Fact]
        public void Test_PageNumberRestartInNewSection() {
            string filePath = Path.Combine(_directoryWithFiles, "SectionPageNumberReset.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var firstSectionFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                firstSectionFooter.AddParagraph().AddPageNumber();

                document.AddParagraph("Section 1");
                var section = document.AddSection();
                section.AddPageNumbering(1);
                section.AddParagraph("Section 2");
                var secondSectionFooter = RequireSectionFooter(document, 1, HeaderFooterValues.Default);
                secondSectionFooter.AddParagraph().AddPageNumber();

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Sections.Count);
                Assert.NotNull(WordPartXml.SectionProperties(document.Sections[1]).GetFirstChild<PageNumberType>());
                var section1 = document.Sections[1];
                var pageNumberType1 = WordPartXml.SectionProperties(section1).GetFirstChild<PageNumberType>();
                Assert.NotNull(pageNumberType1);
                var start = pageNumberType1.Start;
                Assert.NotNull(start);
                Assert.Equal(1, start.Value);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_PageNumberRomanFormat() {
            string filePath = Path.Combine(_directoryWithFiles, "PageNumberRoman.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.Sections[0].AddPageNumbering(1, WordNumberFormat.UpperRoman);
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var para = footer.AddParagraph();
                para.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Format = WordFieldFormat.UpperRoman });
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var sectionA = document.Sections[0];
                var pageNumberTypeA = WordPartXml.SectionProperties(sectionA).GetFirstChild<PageNumberType>();
                Assert.NotNull(pageNumberTypeA);
                var formatA = pageNumberTypeA.Format;
                Assert.NotNull(formatA);
                Assert.Equal(NumberFormatValues.UpperRoman, formatA.Value);
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                Assert.Contains(footer.Fields, f => f.FieldType == WordFieldType.Page && f.FieldFormat.Contains(WordFieldFormat.UpperRoman));
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Theory]
        [InlineData("0")]
        [InlineData("00")]
        [InlineData("000")]
        [InlineData("0000")]
        [InlineData("#")]
        [InlineData("##")]
        [InlineData("###")]
        [InlineData("#,##0")]
        [InlineData("0.00")]
        [InlineData("##0.##")]
        [InlineData("000#")]
        [InlineData("#000")]
        [InlineData("10-20")]
        [InlineData("Page 0")]
        [InlineData("0-00")]
        public void Test_PageNumberCustomFormat(string format) {
            string filePath = Path.Combine(_directoryWithFiles, $"PageNumberCustomFormat_{Guid.NewGuid()}.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var pageNumber = footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });
                pageNumber.CustomFormat = format;
                Assert.Equal(format, pageNumber.CustomFormat);
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.NotNull(WordPartXml.MainPart(document));
                string xml = WordPartXml.Footers(document).First().InnerXml;
                Assert.Contains($"\\@ \"{format}\"", xml);
                var errors = document.ValidateDocument();
                errors = errors.Where(e => e.Id != "Sem_UniqueAttributeValue" && e.Id != "Sch_UnexpectedElementContentExpectingComplex").ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }
    }

    public sealed partial class WordDocumentSettingsRoundTripTests {
        [Fact]
        public void PageNumberGalleriesKeepReservedControlIdsAndPendingNotesOnTheOwnedPackage() {
            using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
            EditPart(fixture, "word/document.xml", root => {
                XElement paragraph = root.Element(W + "body")!.Elements(W + "p").First();
                paragraph.Add(new XElement(Mc + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "w14", W14),
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), Control(611900)),
                    new XElement(Mc + "Fallback", Control(611901)),
                    new XComment("Keep the authored compatibility branches.")));
                paragraph.Add(new XElement(Custom + "unrecognized", Control(9000000)));
            });
            using WordDocument document = WordDocument.Load(fixture);
            WordFootnote note = document.Footnotes.First();
            WordParagraph held = note.Paragraphs!.First();
            var page = document.PageSetup.Header.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.AccentBar });
            document.AddSection();
            page.AppendText("after the page field");
            held.Text = "Pending note body";
            Assert.Contains("Pending note body", document.FindFootnoteNode(note.ReferenceId).InnerText);

            using var saved = new MemoryStream(document.ToBytes());
            using WordDocument reopened = WordDocument.Load(saved);
            Assert.Contains("Pending note body", reopened.FindFootnoteNode(note.ReferenceId).InnerText);
            Assert.Contains(reopened.InspectFields(), field => field.FieldType == WordFieldType.Page);
            WordPartView[] headers = WordPackageView.For(reopened).Main!.Parts(WordPackageView.HeaderRelationshipType).ToArray();
            Assert.Contains(headers, part => part.Root.InnerText.Contains("after the page field"));
            var controls = headers
                .SelectMany(part => part.Root.DescendantElements(WordXml.W, "sdtPr"))
                .Select(properties => properties.Child(WordXml.W, "id").WAttr("val")).OfType<string>();
            Assert.Contains("9000001", controls);

            static XElement Control(int id) => new(W + "sdt",
                new XElement(W + "sdtPr", new XElement(W + "id", new XAttribute(W + "val", id))),
                new XElement(W + "sdtContent", new XElement(W + "r", new XElement(W + "t", "Reserved control."))));
        }
    }
}
