using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CleanupDocument_MergesRunsWithSameFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "CleanupRuns.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph p = document.AddParagraph("Hello");
                p.SetBold();
                p.AddText(" World").SetBold();
                Assert.Equal(2, p.Xml().Elements<Run>().Count());
                document.CleanupDocument();
                Assert.Single(p.Xml().Elements<Run>());
                Assert.Equal("Hello World", p.Text);
                document.Save();
            }
        }

        [Fact]
        public void CleanupDocument_MergesRunsWithDifferentAttributeOrder() {
            string filePath = Path.Combine(_directoryWithFiles, "CleanupRunsAttributes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph p = document.AddParagraph();

                var color1 = new Color();
                color1.SetAttribute(new OpenXmlAttribute("w", "val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "FF0000"));
                color1.SetAttribute(new OpenXmlAttribute("w", "themeColor", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "accent1"));

                var color2 = new Color();
                color2.SetAttribute(new OpenXmlAttribute("w", "themeColor", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "accent1"));
                color2.SetAttribute(new OpenXmlAttribute("w", "val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "FF0000"));

                var run1 = new Run(new RunProperties(color1), new Text("A"));
                var run2 = new Run(new RunProperties(color2), new Text("B"));

                p.Edit(paragraph => paragraph.Append(run1, run2));

                Assert.Equal(2, p.Xml().Elements<Run>().Count());

                document.CleanupDocument(WordDocumentCleanupOptions.MergeIdenticalRuns);

                Assert.Single(p.Xml().Elements<Run>());
                Assert.Equal("AB", p.Xml().InnerText);
                document.Save();
            }
        }

        [Fact]
        public void CleanupDocument_RemovesEmptyRuns() {
            string filePath = Path.Combine(_directoryWithFiles, "CleanupEmptyRuns.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph p = document.AddParagraph("Hello");
                p.Edit(paragraph => paragraph.AppendChild(new Run()));
                Assert.Equal(2, p.Xml().Elements<Run>().Count());
                document.CleanupDocument();
                Assert.Single(p.Xml().Elements<Run>());
                document.Save();
            }
        }

        [Fact]
        public void CleanupDocument_RemovesRedundantRunProperties() {
            string filePath = Path.Combine(_directoryWithFiles, "CleanupRunProperties.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph run = document.AddParagraph("Test");
                run.EditRun(markup => markup.RunProperties = new RunProperties());
                Assert.NotNull(run.RunXml());
                Assert.NotNull(run.RunXml()!.RunProperties);
                document.CleanupDocument();
                Assert.NotNull(run.Xml());
                var firstRun = run.Xml().Elements<Run>().First();
                Assert.Null(firstRun.RunProperties);
                document.Save();
            }
        }

        [Fact]
        public void CleanupDocument_RemovesEmptyParagraphs() {
            string filePath = Path.Combine(_directoryWithFiles, "CleanupEmptyParagraphs.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Hello");
                document.AddParagraph();
                Assert.Equal(2, document.Paragraphs.Count);
                document.CleanupDocument();
                Assert.Single(document.Paragraphs);
                Assert.Equal("Hello", document.Paragraphs.First().Text);
                document.Save();
            }
        }
    }
}