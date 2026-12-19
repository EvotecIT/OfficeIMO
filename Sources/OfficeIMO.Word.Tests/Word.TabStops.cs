using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void RetainedTabStopKeepsItsOwnSlotWhenPositionsAreEqual() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Tabs");
            paragraph.AddTabStop(OfficeLength.Points(72), leader: WordTabLeader.Hyphen);
            WordTabStop second = paragraph.AddTabStop(OfficeLength.Points(72), leader: WordTabLeader.Dot);

            _ = document.Tables;
            second.Leader = WordTabLeader.MiddleDot;

            using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(new[] { WordTabLeader.Hyphen, WordTabLeader.MiddleDot },
                reopened.Paragraphs[0].TabStops.Select(tab => tab.Leader));
        }

        [Fact]
        public void Test_CreatingWordDocumentWithTabStops() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithTabStops.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                Assert.True(document.Settings.DefaultTabStop == OfficeIMO.OfficeLength.Points(720 / 20D));
                Assert.True(document.Settings.CharacterSpacingControl == WordCharacterSpacing.DoNotCompress);

                document.Settings.DefaultTabStop = OfficeIMO.OfficeLength.Points(2880 / 20D);
                document.Settings.CharacterSpacingControl = WordCharacterSpacing.CompressPunctuation;

                Assert.True(document.Settings.DefaultTabStop == OfficeIMO.OfficeLength.Points(2880 / 20D));
                Assert.True(document.Settings.CharacterSpacingControl == WordCharacterSpacing.CompressPunctuation);

                var paragraph = document.AddParagraph("\tFirst Line");

                Assert.True(document.Paragraphs.Count == 1);
                Assert.True(paragraph.TabStops.Count == 0);

                var tab1 = paragraph.AddTabStop(OfficeLength.Points(72));

                Assert.True(paragraph.TabStops.Count == 1);

                var tab2 = paragraph.AddTabStop(OfficeLength.Points(72));
                tab2.Alignment = WordTabAlignment.Left;
                tab2.Leader = WordTabLeader.Hyphen;
                tab2.Position = OfficeLength.Points(72);

                paragraph.AddText("\tMore text");

                Assert.True(paragraph.TabStops.Count == 2);

                var paragraph1 = document.AddParagraph("\tNext Line");

                var tab3 = paragraph1.AddTabStop(OfficeLength.Points(250));
                tab3.Leader = WordTabLeader.Hyphen;

                var tab4 = paragraph1.AddTabStop(OfficeLength.Points(144));
                paragraph1.AddText("\tEven more text");


                var tab5 = paragraph1.AddTabStop(OfficeLength.Points(216), WordTabAlignment.Decimal, WordTabLeader.MiddleDot);
                paragraph1.AddText("\tLast more text");

                Assert.True(paragraph.TabStops.Count == 2);
                Assert.True(paragraph1.TabStops.Count == 3);

                Assert.True(document.Paragraphs.Count == 5);
                // First paragraph with 2 runs, having 2 tab stops
                Assert.True(document.Paragraphs[0].TabStops.Count == 2);
                Assert.True(document.Paragraphs[1].TabStops.Count == 2);
                // Actual new paragraph with 3 runs, having 3 tab stops
                Assert.True(document.Paragraphs[2].TabStops.Count == 3);
                Assert.True(document.Paragraphs[3].TabStops.Count == 3);
                Assert.True(document.Paragraphs[4].TabStops.Count == 3);

                // two WordParagraphs, share same Paragraph, and same ParagraphProperties, so the tab stops are shared
                Assert.True(document.Paragraphs[0].TabStops[0].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[0].TabStops[0].Leader == WordTabLeader.None);
                Assert.True(document.Paragraphs[0].TabStops[0].Position == OfficeLength.Points(72));

                Assert.True(document.Paragraphs[0].TabStops[1].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[0].TabStops[1].Leader == WordTabLeader.Hyphen);
                Assert.True(document.Paragraphs[0].TabStops[1].Position == OfficeLength.Points(72));

                // three WordParagraphs, share same Paragraph, and same ParagraphProperties, so the tab stops are shared
                Assert.True(document.Paragraphs[2].TabStops[0].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[2].TabStops[0].Leader == WordTabLeader.Hyphen);
                Assert.True(document.Paragraphs[2].TabStops[0].Position == OfficeLength.Points(250));

                Assert.True(document.Paragraphs[3].TabStops[1].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[3].TabStops[1].Leader == WordTabLeader.None);
                Assert.True(document.Paragraphs[3].TabStops[1].Position == OfficeLength.Points(144));

                Assert.True(document.Paragraphs[4].TabStops[2].Alignment == WordTabAlignment.Decimal);
                Assert.True(document.Paragraphs[4].TabStops[2].Leader == WordTabLeader.MiddleDot);
                Assert.True(document.Paragraphs[4].TabStops[2].Position == OfficeLength.Points(216));

                Assert.True(document.Sections[0].Paragraphs[0].TabStops.Count == 2);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTabStops.docx"))) {
                Assert.True(document.Settings.DefaultTabStop == OfficeIMO.OfficeLength.Points(2880 / 20D));
                Assert.True(document.Settings.CharacterSpacingControl == WordCharacterSpacing.CompressPunctuation);

                Assert.True(document.Paragraphs.Count == 5);
                // First paragraph with 2 runs, having 2 tab stops
                Assert.True(document.Paragraphs[0].TabStops.Count == 2);
                Assert.True(document.Paragraphs[1].TabStops.Count == 2);
                // Actual new paragraph with 3 runs, having 3 tab stops
                Assert.True(document.Paragraphs[2].TabStops.Count == 3);
                Assert.True(document.Paragraphs[3].TabStops.Count == 3);
                Assert.True(document.Paragraphs[4].TabStops.Count == 3);

                // two WordParagraphs, share same Paragraph, and same ParagraphProperties, so the tab stops are shared
                Assert.True(document.Paragraphs[0].TabStops[0].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[0].TabStops[0].Leader == WordTabLeader.None);
                Assert.True(document.Paragraphs[0].TabStops[0].Position == OfficeLength.Points(72));

                Assert.True(document.Paragraphs[0].TabStops[1].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[0].TabStops[1].Leader == WordTabLeader.Hyphen);
                Assert.True(document.Paragraphs[0].TabStops[1].Position == OfficeLength.Points(72));

                // three WordParagraphs, share same Paragraph, and same ParagraphProperties, so the tab stops are shared
                Assert.True(document.Paragraphs[2].TabStops[0].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[2].TabStops[0].Leader == WordTabLeader.Hyphen);
                Assert.True(document.Paragraphs[2].TabStops[0].Position == OfficeLength.Points(250));

                Assert.True(document.Paragraphs[3].TabStops[1].Alignment == WordTabAlignment.Left);
                Assert.True(document.Paragraphs[3].TabStops[1].Leader == WordTabLeader.None);
                Assert.True(document.Paragraphs[3].TabStops[1].Position == OfficeLength.Points(144));

                Assert.True(document.Paragraphs[4].TabStops[2].Alignment == WordTabAlignment.Decimal);
                Assert.True(document.Paragraphs[4].TabStops[2].Leader == WordTabLeader.MiddleDot);
                Assert.True(document.Paragraphs[4].TabStops[2].Position == OfficeLength.Points(216));

                Assert.True(document.Sections[0].Paragraphs[0].TabStops.Count == 2);

                document.Paragraphs[4].TabStops[2].Position = OfficeLength.Points(288);
                document.Paragraphs[4].TabStops[2].Alignment = WordTabAlignment.Right;

                var tab4 = document.Paragraphs[4].AddTabStop(OfficeLength.Points(144), WordTabAlignment.Bar, WordTabLeader.Dot);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTabStops.docx"))) {
                Assert.True(document.Paragraphs[4].TabStops[2].Alignment == WordTabAlignment.Right);
                Assert.True(document.Paragraphs[4].TabStops[2].Leader == WordTabLeader.MiddleDot);
                Assert.True(document.Paragraphs[4].TabStops[2].Position == OfficeLength.Points(288));

                Assert.True(document.Paragraphs[4].TabStops[3].Alignment == WordTabAlignment.Bar);
                Assert.True(document.Paragraphs[4].TabStops[3].Leader == WordTabLeader.Dot);
                Assert.True(document.Paragraphs[4].TabStops[3].Position == OfficeLength.Points(144));

            }
        }
    }
}
