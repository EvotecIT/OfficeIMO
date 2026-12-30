using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("1.0.0", "16.0000")]
        [InlineData("16", "16.0000")]
        [InlineData("16.65536", "16.0000")]
        [InlineData("1.0", "1.0")]
        [InlineData("12.0000", "12.0000")]
        public void SavingReplacesOnlyAnApplicationVersionWordRefuses(string version, string saved) {
            string filePath = Path.Combine(_directoryWithFiles, "ApplicationVersionWordRefuses.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Text");
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, true)) {
                DocumentFormat.OpenXml.Packaging.ExtendedFilePropertiesPart part = package.ExtendedFilePropertiesPart ?? package.AddExtendedFilePropertiesPart();
                part.Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(new DocumentFormat.OpenXml.ExtendedProperties.ApplicationVersion(version));
            }

            using (WordDocument document = WordDocument.Load(filePath)) document.Save();

            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, false)) {
                Assert.Equal(saved, package.ExtendedFilePropertiesPart!.Properties!.ApplicationVersion!.Text);
            }
        }

        [Fact]
        public void Test_CreatingDocumentWithProperties() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithProperties.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                document.Properties.Title = "This is a test for Title";
                document.Properties.Category = "This is a test for Category";

                var paragraph = document.AddParagraph("Basic paragraph - Page 1");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                document.AddPageBreak();

                paragraph = document.AddParagraph("Basic paragraph - Page 2");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                document.AddPageBreak();

                paragraph = document.AddParagraph("Basic paragraph - Page 3");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                Assert.True(document.Paragraphs.Count == 5, "Paragraphs count doesn't match. Provided: " + document.Paragraphs.Count);
                Assert.True(document.PageBreaks.Count() == 2, "PageBreaks count doesn't match. Provided: " + document.PageBreaks.Count);
                Assert.True(document.Sections[0].Paragraphs.Count == 5, "Paragraphs count doesn't match for section. Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Sections[0].PageBreaks.Count == 2, "PageBreaks count doesn't match for section. Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Properties.Title == "This is a test for Title", "Wrong title");
                Assert.True(document.Properties.Category == "This is a test for Category", "Wrong category");
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithProperties.docx"))) {
                Assert.True(document.Paragraphs.Count == 5, "Paragraphs count doesn't match (load). Provided: " + document.Paragraphs.Count);
                Assert.True(document.PageBreaks.Count() == 2, "PageBreaks count doesn't match (load). Provided: " + document.PageBreaks.Count);
                Assert.True(document.Sections[0].Paragraphs.Count == 5, "Paragraphs count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Sections[0].PageBreaks.Count == 2, "PageBreaks count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Properties.Title == "This is a test for Title", "Wrong title (load)");
                Assert.True(document.Properties.Category == "This is a test for Category", "Wrong category (load)");
            }
        }
        [Fact]
        public void Test_CreatingDocumentWithCustomProperties() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithCustomProperties.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                document.Properties.Title = "This is a test for Title";
                document.Properties.Category = "This is a test for Category";

                var paragraph = document.AddParagraph("Basic paragraph - Page 1");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                document.AddPageBreak();

                paragraph = document.AddParagraph("Basic paragraph - Page 2");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                document.AddPageBreak();

                paragraph = document.AddParagraph("Basic paragraph - Page 3");
                paragraph.Alignment = OfficeAlignment.Center;
                paragraph.Color = OfficeIMO.OfficeColor.Red;

                string date = "7/7/2011 10:48";
                DateTime dateTime = DateTime.ParseExact(date, "M/d/yyyy hh:mm", CultureInfo.CurrentCulture);

                document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(dateTime));
                document.CustomProperties.Set("MyName", new OfficeCustomProperty("Evotec"));
                document.CustomProperties.Set("IsTodayGreatDay", new OfficeCustomProperty(true));

                Assert.True(document.ApplicationProperties.Application == "", "Application not matching?");

                document.ApplicationProperties.Application = "OfficeIMO C#";
                document.ApplicationProperties.ApplicationVersion = "1.1000";

                //Assert.True(document.CustomProperties["TestProperty"].Value == dateTime, "Custom property should be as expected");
                Assert.True((bool)document.CustomProperties["IsTodayGreatDay"].Value == true, "Custom property should be as expected");
                Assert.True((string)document.CustomProperties["MyName"].Value == "Evotec", "Custom property should be as expected");

                Assert.True(document.Paragraphs.Count == 5, "Paragraphs count doesn't match. Provided: " + document.Paragraphs.Count);
                Assert.True(document.PageBreaks.Count() == 2, "PageBreaks count doesn't match. Provided: " + document.PageBreaks.Count);
                Assert.True(document.Sections[0].Paragraphs.Count == 5, "Paragraphs count doesn't match for section. Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Sections[0].PageBreaks.Count == 2, "PageBreaks count doesn't match for section. Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Properties.Title == "This is a test for Title", "Wrong title");
                Assert.True(document.Properties.Category == "This is a test for Category", "Wrong category");

                Assert.True(document.ApplicationProperties.Application == "OfficeIMO C#", "Application not matching?");
                Assert.True(document.ApplicationProperties.ApplicationVersion == "1.1000", "Application version not matching?");
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithCustomProperties.docx"))) {
                string date = "7/7/2011 10:48";
                DateTime dateTime = DateTime.ParseExact(date, "M/d/yyyy hh:mm", CultureInfo.CurrentCulture);

                //Assert.True((DateTime) document.CustomProperties["TestProperty"].Value == dateTime, "Custom property should be as expected");
                Assert.True((bool)document.CustomProperties["IsTodayGreatDay"].Value == true, "Custom property should be as expected");
                Assert.True((string)document.CustomProperties["MyName"].Value == "Evotec", "Custom property should be as expected");

                document.CustomProperties.Set("MyName", new OfficeCustomProperty("Przemysław Kłys"));

                Assert.True((string)document.CustomProperties["MyName"].Value == "Przemysław Kłys", "Custom property should be as expected");

                Assert.True(document.Paragraphs.Count == 5, "Paragraphs count doesn't match (load). Provided: " + document.Paragraphs.Count);
                Assert.True(document.PageBreaks.Count() == 2, "PageBreaks count doesn't match (load). Provided: " + document.PageBreaks.Count);
                Assert.True(document.Sections[0].Paragraphs.Count == 5, "Paragraphs count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Sections[0].PageBreaks.Count == 2, "PageBreaks count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Properties.Title == "This is a test for Title", "Wrong title (load)");
                Assert.True(document.Properties.Category == "This is a test for Category", "Wrong category (load)");

                Assert.True(document.ApplicationProperties.Application == "OfficeIMO C#", "Application not matching?");
                Assert.True(document.ApplicationProperties.ApplicationVersion == "1.1000", "Application version not matching?");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithCustomProperties.docx"))) {

                string date = "7/7/2011 10:48";
                DateTime dateTime = DateTime.ParseExact(date, "M/d/yyyy hh:mm", CultureInfo.CurrentCulture);

                //Assert.True((DateTime)document.CustomProperties["TestProperty"].Value == dateTime, "Custom property should be as expected");
                Assert.True((bool)document.CustomProperties["IsTodayGreatDay"].Value == true, "Custom property should be as expected");
                Assert.True((string)document.CustomProperties["MyName"].Value == "Przemysław Kłys", "Custom property should be as expected");

                Assert.True(document.Paragraphs.Count == 5, "Paragraphs count doesn't match (load). Provided: " + document.Paragraphs.Count);
                Assert.True(document.PageBreaks.Count() == 2, "PageBreaks count doesn't match (load). Provided: " + document.PageBreaks.Count);
                Assert.True(document.Sections[0].Paragraphs.Count == 5, "Paragraphs count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Sections[0].PageBreaks.Count == 2, "PageBreaks count doesn't match for section (load). Provided: " + document.Sections[0].Paragraphs.Count);
                Assert.True(document.Properties.Title == "This is a test for Title", "Wrong title (load)");
                Assert.True(document.Properties.Category == "This is a test for Category", "Wrong category (load)");

                Assert.True(document.ApplicationProperties.Application == "OfficeIMO C#", "Application not matching?");
                Assert.True(document.ApplicationProperties.ApplicationVersion == "1.1000", "Application version not matching?");
                document.Save();
            }
        }
        [Fact]
        public void Test_ReadPageBreakProperty() {
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryDocuments, "EmptyDocumentWithParagraphPropertyPageBreakBefore.docx"))) {
                Assert.True(document.Paragraphs[0].PageBreakBefore);
            }
        }
        [Fact]
        public void Test_SettingPageBreakProperty() {
            bool stateBefore;
            string originalFile = Path.Combine(_directoryDocuments, "EmptyDocumentWithParagraphPropertyPageBreakBefore.docx");
            string tempFile = Path.GetTempFileName();

            using (WordDocument document = WordDocument.Load(originalFile)) {
                stateBefore = document.Paragraphs[0].PageBreakBefore;
                document.Paragraphs[0].PageBreakBefore = false;
                document.Save(tempFile);
            }
            using (WordDocument document = WordDocument.Load(tempFile)) {
                Assert.True(document.Paragraphs[0].PageBreakBefore != stateBefore);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void TheRightToLeftMarkOfARunGoesWithItsArabicText(bool reopened) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("\u0645\u0631\u062D\u0628\u0627.").RightToLeft = true;
            using WordDocument? loaded = reopened ? WordDocument.Load(new MemoryStream(document.ToBytes())) : null;
            WordDocument edited = loaded ?? document;
            edited.Paragraphs[0].Text = "Latin.";
            using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(edited.ToBytes()), false);
            // A mark that is already in the file may be the author's, so it stays.
            Assert.Equal(reopened, saved.MainDocumentPart!.Document!.Descendants<Run>().Single().RunProperties?.RightToLeftText != null);
        }

        [Fact]
        public void ArabicTextInARightToLeftParagraphIsMarkedOnItsRuns() {
            using WordDocument document = WordDocument.Create();
            WordParagraph line = document.AddParagraph("مرحبا.");
            line.RightToLeft = true;
            line.AddText("الميناء (");
            line.AddText("Latin");
            document.AddParagraph("مرحبا.");
            WordParagraph linked = document.AddParagraph();
            linked.AddHyperlink("مرحبا.", new Uri("https://example.com"));
            linked.RightToLeft = true;

            using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Assert.Equal(new[] { true, true, false, false, true }, saved.MainDocumentPart!.Document!.Descendants<Run>().Select(run => run.RunProperties?.RightToLeftText != null));
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(saved));
        }

        [Fact]
        public void ArabicTextInAFieldResultIsMarkedOnItsRun() {
            var file = new MemoryStream();
            using (WordprocessingDocument created = WordprocessingDocument.Create(file, DocumentFormat.OpenXml.WordprocessingDocumentType.Document)) {
                created.AddMainDocumentPart().Document = new Document(new Body(new Paragraph(
                    new ParagraphProperties(new BiDi()),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }, new FieldCode(" QUOTE Latin "),
                        new FieldChar { FieldCharType = FieldCharValues.Separate }, new Text("Latin"),
                        new FieldChar { FieldCharType = FieldCharValues.End }))));
            }
            file.Position = 0;
            using WordDocument document = WordDocument.Load(file);
            document.Paragraphs[0].GetRuns().Single().Text = "مرحبا.";

            using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Run run = Assert.Single(saved.MainDocumentPart!.Document!.Descendants<Run>());
            Assert.Equal("مرحبا.", Assert.Single(run.Elements<Text>()).Text);
            Assert.NotNull(run.RunProperties?.RightToLeftText);
        }

        [Fact]
        public void ArabicSourcesInARightToLeftParagraphAreMarkedWhenTheFieldsAreFilled() {
            using WordDocument document = WordDocument.Create();
            document.AddBibliographySource(new WordBibliographySource("A", WordBibliographySourceType.Book) { Author = "مرحبا", Title = "الميناء", Year = "2024" });
            document.AddBibliographySource(new WordBibliographySource("B", WordBibliographySourceType.Book) { Author = "Robin Vale", Title = "Tides", Year = "2024" });
            foreach (string tag in new[] { "A", "B" }) {
                WordParagraph line = document.AddParagraph();
                line.RightToLeft = true;
                line.AddCitation(tag);
            }
            WordParagraph list = document.AddParagraph();
            list.RightToLeft = true;
            list.AddField(WordFieldType.Bibliography);

            using WordprocessingDocument saved = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Assert.Equal(new[] { true, false, true }, saved.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Select(paragraph =>
                paragraph.Descendants<Text>().All(text => ((Run)text.Parent!).RunProperties?.RightToLeftText != null)));
        }

        [Fact]
        public void Test_ReadBiDiProperty() {
            string tempFile = Path.GetTempFileName();
            using (WordDocument document = WordDocument.Create(tempFile)) {
                document.AddParagraph("BiDi paragraph").RightToLeft = true;
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(tempFile)) {
                Assert.True(document.Paragraphs[0].RightToLeft);
            }
        }

        [Fact]
        public void Test_SettingBiDiProperty() {
            bool stateBefore;
            string originalFile = Path.Combine(_directoryDocuments, "EmptyDocument.docx");
            string tempFile = Path.GetTempFileName();

            using (WordDocument document = WordDocument.Load(originalFile)) {
                stateBefore = document.Paragraphs[0].RightToLeft;
                document.Paragraphs[0].RightToLeft = !stateBefore;
                document.Save(tempFile);
            }

            using (WordDocument document = WordDocument.Load(tempFile)) {
                Assert.True(document.Paragraphs[0].RightToLeft != stateBefore);
            }
        }

        [Fact]
        public void Test_SetStyleId() {
           
            string originalFile = Path.Combine(_directoryDocuments, "EmptyDocument.docx");
            string tempFile = Path.GetTempFileName();

            using (WordDocument document = WordDocument.Load(originalFile)) {

                var p1 = document.Paragraphs[0];
                p1.Text = "Chapter1";
                p1.StyleId(WordParagraphStyle.Heading1.ToString());
                var p2 = document.AddParagraph("Chatper2").Style(WordParagraphStyle.Heading1);
                Assert.NotNull(p1.Style);
                Assert.NotNull(p2.Style);
                var style1 = p1.Style!.Value;
                var style2 = p2.Style!.Value;
                Assert.True(style1 == style2);
                document.Save(tempFile);
               
            }
            using (WordDocument document = WordDocument.Load(tempFile)) {
                var p3 = document.Paragraphs[0];
                var p4 = document.Paragraphs[1];
                Assert.NotNull(p3.Style);
                Assert.NotNull(p4.Style);
                var style3 = p3.Style!.Value;
                var style4 = p4.Style!.Value;
                Assert.True(style3 == style4);
            }
        }
    }
}
