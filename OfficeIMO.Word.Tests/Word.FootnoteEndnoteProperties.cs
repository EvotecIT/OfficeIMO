using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Tests configuring footnote and endnote properties.
    /// </summary>
    public partial class Word {
        [Fact]
        public void AddingASectionPreservesTheEarlierSectionsNoteRestartSettings() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].AddFootnoteProperties(WordNumberFormat.UpperLetter,
                WordFootnotePosition.PageBottom, WordNoteNumberRestart.EachSection, 3);
            document.Sections[0].AddEndnoteProperties(WordNumberFormat.LowerLetter,
                WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.EachSection, 9);
            document.AddParagraph("FIRST");
            document.AddSection().AddParagraph("SECOND");
            Assert.Equal(WordNoteNumberRestart.EachSection, document.Sections[0].FootnoteSettings.NumberingRestart);
            Assert.Equal(WordNoteNumberRestart.EachSection, document.Sections[0].EndnoteSettings.NumberingRestart);
            Assert.Null(document.Sections[1].FootnoteSettings.NumberingRestart);
            Assert.Null(document.Sections[1].EndnoteSettings.NumberingRestart);
            Assert.Empty(document.ValidateDocument());
            using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Docx })));
            Assert.Equal(WordNoteNumberRestart.EachSection, restored.Sections[0].FootnoteSettings.NumberingRestart);
            Assert.Equal(WordNoteNumberRestart.EachSection, restored.Sections[0].EndnoteSettings.NumberingRestart);
        }

        /// <summary>
        /// Creates a document, sets footnote and endnote options, and reloads it.
        /// </summary>
        [Fact]
        public void Test_FootnoteEndnotePropertiesRoundtrip() {
            string filePath = Path.Combine(_directoryWithFiles, "FootnoteEndnoteProperties.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddFootnoteProperties(WordNumberFormat.LowerRoman,
                                            WordFootnotePosition.PageBottom,
                                            WordNoteNumberRestart.EachSection,
                                            5);
                document.AddEndnoteProperties(WordNumberFormat.Decimal,
                                            WordEndnotePosition.SectionEnd,
                                            WordNoteNumberRestart.EachSection,
                                            5);
                Assert.Empty(document.ValidateDocument());
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var section = document.Sections[0];
                var footProps = WordPartXml.SectionProperties(section).GetFirstChild<FootnoteProperties>();
                Assert.NotNull(footProps);
                Assert.Equal(NumberFormatValues.LowerRoman, footProps!.NumberingFormat!.Val!.Value);
                Assert.Equal(FootnotePositionValues.PageBottom, footProps.FootnotePosition!.Val!.Value);
                Assert.Equal(RestartNumberValues.EachSection, footProps.NumberingRestart!.Val!.Value);
                Assert.Equal(5, footProps.NumberingStart!.Val!.Value);

                var endProps = WordPartXml.SectionProperties(section).GetFirstChild<EndnoteProperties>();
                Assert.NotNull(endProps);
                Assert.Equal(NumberFormatValues.Decimal, endProps!.NumberingFormat!.Val!.Value);
                Assert.Equal(EndnotePositionValues.SectionEnd, endProps.EndnotePosition!.Val!.Value);
                Assert.Equal(RestartNumberValues.EachSection, endProps.NumberingRestart!.Val!.Value);
                Assert.Equal(5, endProps.NumberingStart!.Val!.Value);
            }
        }
    }
}
