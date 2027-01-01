using OfficeIMO.Word.Pdf;
using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public class TableLayoutCacheTests {
        [Fact]
        public void ColumnWidthsAreRecomputedAfterTableChanges() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 2);
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            table.Rows[1].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));

            TableLayout first = TableLayoutCache.GetLayout(table);
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            table.Rows[1].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
            TableLayout second = TableLayoutCache.GetLayout(table);

            Assert.NotSame(first, second);
            Assert.Equal(2, first.ColumnWidths.Length);
            Assert.Equal(72f, first.ColumnWidths[0]);
            Assert.Equal(144f, second.ColumnWidths[0]);
        }

        [Fact]
        public void WiderCellPreferredWidthsExpandGridColumns() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.GridColumnWidths = new List<int> { 720, 720 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(720) * 635)));

            TableLayout layout = TableLayoutCache.GetLayout(table);

            Assert.Equal(72f, layout.ColumnWidths[0]);
            Assert.Equal(36f, layout.ColumnWidths[1]);
        }

        [Fact]
        public void DxaWidthOfTwentyFourHundredTwipsIsPreservedWhenAuthored() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(720) * 635)));

            TableLayout layout = TableLayoutCache.GetLayout(table);

            Assert.Equal(120f, layout.ColumnWidths[0]);
            Assert.Equal(36f, layout.ColumnWidths[1]);
        }

        [Fact]
        public void RowGridBeforeOffsetsCellsAndUncoveredColumnsAreLeftOut() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 3);
            foreach (WordTableRow row in table.Rows)
                foreach (WordTableCell cell in row.Cells) cell.Width = WordTableWidth.Length(OfficeLength.Points(36));
            table.GridColumnWidths = new List<int>().Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            // Only the offset cell supplies a width constraint in this layout probe.
            foreach (WordTableRow row in table.Rows)
                foreach (WordTableCell cell in row.Cells) cell.Width = null;
            table.Rows[1].Cells[2].Remove();
            AddGridOffset(table.Rows[1], "gridBefore", "1");
            AddGridOffset(table.Rows[1], "gridAfter", "1");
            table.Rows[1].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));

            TableLayout layout = TableLayoutCache.GetLayout(table);

            // No cell covers the column that gridAfter adds, so Word gives the table three columns.
            Assert.Equal(3, layout.ColumnWidths.Length);
            Assert.Equal(0, layout.GetRowStartColumn(0));
            Assert.Equal(1, layout.GetRowStartColumn(1));
            Assert.Equal(144f, layout.ColumnWidths[1]);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void OversizedRowGridOffsetsAreRejectedBeforeColumnArraysAreAllocated(bool before) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            table.GridColumnWidths = new List<int>().Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            AddGridOffset(table.Rows[0], before ? "gridBefore" : "gridAfter", "16385");

            Assert.Throws<InvalidDataException>(() => TableLayoutCache.GetLayout(table));
        }

        [Fact]
        public void CombinedRowGridOffsetsAreRejectedBeforeColumnArraysAreAllocated() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 1);
            table.GridColumnWidths = new List<int>().Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
            AddGridOffset(table.Rows[0], "gridBefore", "16384");
            AddGridOffset(table.Rows[0], "gridAfter", "16384");
            table.Rows[0].Cells[0].HorizontalMerge = WordCellMerge.Continue;

            Assert.Throws<InvalidDataException>(() => TableLayoutCache.GetLayout(table));
        }

        private static void AddGridOffset(WordTableRow row, string name, string value) {
            var properties = row.AddTableRowProperties();
            var offset = properties.CreateElement(properties.NamespaceId, name);
            offset.SetAttribute(properties.NamespaceId, "val", value);
            properties.Append(offset);
        }

        [Fact]
        public void NestedTableWidthsPropagateToParent() {
            using WordDocument document = WordDocument.Create();
            WordTable outer = document.AddTable(1, 2);
            outer.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
            outer.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(720) * 635)));

            WordTable inner = outer.Rows[0].Cells[1].AddTable(1, 1);
            inner.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));

            TableLayout outerLayout = TableLayoutCache.GetLayout(outer);
            Assert.Equal(144f, outerLayout.ColumnWidths[1]);

            TableLayout innerLayout = TableLayoutCache.GetLayout(inner);
            TableLayout innerLayoutSecond = TableLayoutCache.GetLayout(inner);
            Assert.NotSame(innerLayout, innerLayoutSecond);
            Assert.Equal(144f, innerLayout.ColumnWidths[0]);
            Assert.Equal(144f, innerLayoutSecond.ColumnWidths[0]);
        }

        [Fact]
        public void RecursiveNestedTablesAreMeasured() {
            using WordDocument document = WordDocument.Create();
            WordTable outer = document.AddTable(1, 1);
            outer.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(720) * 635)));
            WordTable middle = outer.Rows[0].Cells[0].AddTable(1, 1);
            middle.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(720) * 635)));
            WordTable inner = middle.Rows[0].Cells[0].AddTable(1, 1);
            inner.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));

            TableLayout outerLayout = TableLayoutCache.GetLayout(outer);
            Assert.Equal(144f, outerLayout.ColumnWidths[0]);

            TableLayout middleLayout = TableLayoutCache.GetLayout(middle);
            Assert.Equal(144f, middleLayout.ColumnWidths[0]);
            TableLayout innerLayout = TableLayoutCache.GetLayout(inner);
            Assert.Equal(144f, innerLayout.ColumnWidths[0]);
        }

        [Fact]
        public void ExcessiveNestedTableDepthIsRejectedBeforeRecursiveLayoutCanOverflow() {
            using WordDocument document = WordDocument.Create();
            WordTable root = document.AddTable(1, 1);
            WordTable current = root;
            for (int depth = 0; depth < 128; depth++) {
                current = current.Rows[0].Cells[0].AddTable(1, 1);
            }

            Assert.Throws<InvalidDataException>(() => TableLayoutCache.GetLayout(root));
        }

        [Fact]
        public void StyleTabStopInspectionIsBoundedEvenWhenEntriesAreInvalid() {
            // Missing positions consume inspection budget without becoming
            // layout stops. The preceding boundary control proves that the
            // valid tail is usable rather than all style tabs being ignored.
            foreach (var sample in new[] {
                (InvalidStopCount: 1_023, ExpectedAdvance: 72D),
                (InvalidStopCount: 1_024, ExpectedAdvance: 36D)
            }) {
                using WordDocument document = WordDocument.Create();
                document.Settings.DefaultTabStop = OfficeIMO.OfficeLength.Points(720 / 20D);
                document.Settings.FontFamily = "Helvetica";
                WordParagraph paragraph = document.AddParagraph("A");
                paragraph.FontFamily = "Helvetica";
                paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                paragraph.AddTab().AddText("B");
                const string styleId = "HostileTabStops";
                var tabs = new W.Tabs();
                for (int index = 0; index < sample.InvalidStopCount; index++) {
                    tabs.Append(new W.TabStop { Val = W.TabStopValues.Left });
                }

                tabs.Append(new W.TabStop { Position = 1_440, Val = W.TabStopValues.Left });
                WordPartXml.EditStyles(document, stylesXml => {
                    W.Styles styles = stylesXml;
                    styles.Append(new W.Style(
                        new W.StyleName { Val = styleId },
                        new W.StyleParagraphProperties(tabs)) {
                        Type = W.StyleValues.Paragraph,
                        StyleId = styleId
                    });
                });
                paragraph.Edit(xml => xml.ParagraphProperties ??= new W.ParagraphProperties());
                paragraph.Edit(xml => xml.ParagraphProperties.ParagraphStyleId = new W.ParagraphStyleId { Val = styleId });

                using var pdf = PdfPigDocument.Open((document.ToPdf(new WordPdfExportOptions {
                    IncludePageNumbers = false,
                    PdfOptions = new PdfCreateOptions { FontFamily = "Helvetica", ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
                })).ToBytes());
                var page = Assert.Single(pdf.GetPages());
                Assert.Equal("AB", string.Concat(page.Letters.Select(letter => letter.Value)));
                var first = Assert.Single(page.Letters, letter => letter.Value == "A");
                var second = Assert.Single(page.Letters, letter => letter.Value == "B");
                Assert.Equal(sample.ExpectedAdvance, second.StartBaseLine.X - first.StartBaseLine.X, 3);
            }
        }
    }
}
