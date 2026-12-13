using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public class MarkdownTableAndCodeLayoutTests {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void MarkdownQuoteRuleRequiresATheme(bool themed) {
            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse("> Source quote\n").ToWord(
                new MarkdownWordExportOptions { Theme = themed ? OfficeIMO.Markdown.MarkdownVisualTheme.Default() : null });
            var quote = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Source quote");
            Assert.True(quote.IndentationBefore > OfficeLength.Zero);
            Assert.Equal(themed ? WordBorderStyle.Single : (WordBorderStyle?)null, quote.Borders.LeftStyle);
        }

        [Fact]
        public void MarkdownTablesWithoutAThemeKeepPlainNativeFormatting() {
            const string markdown = "| Item | Default | Authored |\n| --- | --- | ---: |\n| A | 12 | 12 |\n";
            using var document = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord();
            var table = Assert.Single(document.Tables);
            Assert.Equal(WordTableStyle.TableNormal, table.Style);
            Assert.True(table.Rows[0].RepeatHeaderRowAtTheTopOfEachPage);
            Assert.False(table.Rows[1].RepeatHeaderRowAtTheTopOfEachPage);
            foreach (var cell in table.Rows.SelectMany(row => row.Cells)) {
                Assert.Null(cell.ShadingFillColor);
                Assert.True(cell.Borders.BottomStyle is null or WordBorderStyle.None);
                Assert.True(cell.Borders.LeftStyle is null or WordBorderStyle.None);
                Assert.All(cell.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()), run => Assert.False(run.Bold));
            }
            Assert.Null(table.Rows[1].Cells[1].Paragraphs[0].ParagraphAlignment);
            Assert.Equal(WordParagraphAlignment.Right, table.Rows[1].Cells[2].Paragraphs[0].ParagraphAlignment);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void MarkdownThemesRepeatOnlyAuthoredTableHeadersAndKeepSelectedEmphasis(bool fromOfficeTheme, bool emphasizeHeader) {
            var markdown = OfficeIMO.Markdown.MarkdownDocument.Parse("| Header | Count |\n| --- | --- |\n| A | 12 |\n");
            markdown.AddTable(table => table.Row("B", "34"));
            var theme = fromOfficeTheme
                ? OfficeIMO.Markdown.MarkdownVisualTheme.FromOfficeTheme(OfficeTheme.Modern)
                : OfficeIMO.Markdown.MarkdownVisualTheme.WordLike();
            theme.Table.EmphasizeHeader = emphasizeHeader;
            using var document = markdown.ToWord(new MarkdownWordExportOptions {
                Theme = theme
            });

            Assert.Equal(2, document.Tables.Count);
            Assert.True(document.Tables[0].Rows[0].RepeatHeaderRowAtTheTopOfEachPage);
            Assert.True(document.Tables[0].ConditionalFormattingFirstRow);
            Assert.False(document.Tables[0].Rows[1].RepeatHeaderRowAtTheTopOfEachPage);
            if (!fromOfficeTheme)
                Assert.Equal(emphasizeHeader, document.Tables[0].Rows[0].Cells[0].Paragraphs[0].GetRuns().Single(run => run.Text == "Header").Bold);
            Assert.False(document.Tables[0].Rows[1].Cells[0].Paragraphs[0].GetRuns().Single(run => run.Text == "A").Bold);
            var headerlessRow = Assert.Single(document.Tables[1].Rows);
            Assert.False(headerlessRow.RepeatHeaderRowAtTheTopOfEachPage);
            Assert.False(document.Tables[1].ConditionalFormattingFirstRow);
            Assert.Equal("B", string.Concat(headerlessRow.Cells[0].Paragraphs[0].GetRuns().Select(run => run.Text)));
            Assert.All(document.Tables[1].Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs).SelectMany(paragraph => paragraph.GetRuns()),
                run => Assert.False(run.Bold));
            string headerFill = theme.Palette.TableHeaderBackground.ToRgbHex();
            string? ResolveCellFill(WordTableCell cell) => WordRunFormatting.ResolveShadingFillColorHex(
                WordRunFormatting.ResolveTableCellShading(cell), document)?.ToUpperInvariant();
            if (emphasizeHeader)
                Assert.Equal(headerFill, ResolveCellFill(document.Tables[0].Rows[0].Cells[0]));
            Assert.NotEqual(headerFill, ResolveCellFill(headerlessRow.Cells[0]));
        }

        [Fact]
        public void MarkdownTable_UsesHorizontalRulesAndLeavesSpaceAfterIt() {
            string md = "| Item | Qty |\n|---|---:|\n| Licences | 12 |\n\nAfter the table.\n";
            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new OfficeIMO.Word.Markdown.MarkdownWordExportOptions { Theme = OfficeIMO.Markdown.MarkdownVisualTheme.Default() });

            var table = doc.Tables.Single();
            foreach (var cell in table.Rows.SelectMany(row => row.Cells)) {
                Assert.True(cell.Borders.LeftStyle is null or WordBorderStyle.None);
                Assert.True(cell.Borders.RightStyle is null or WordBorderStyle.None);
                Assert.Equal(WordBorderStyle.Single, cell.Borders.BottomStyle);
            }

            Paragraph after = Assert.IsType<Paragraph>(WordPartXml.Body(doc).Elements<Table>().Single().NextSibling());
            Assert.True(int.Parse(after.ParagraphProperties!.SpacingBetweenLines!.Before!.Value!) >= 200);
        }

        [Fact]
        public void MarkdownCodeBlock_KeepsItsRuleOffTheText() {
            string md = "```powershell\nGet-Process\n```\n";
            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new OfficeIMO.Word.Markdown.MarkdownWordExportOptions { Theme = OfficeIMO.Markdown.MarkdownVisualTheme.Default() });

            var code = doc.Paragraphs.First(paragraph => paragraph.Text.Contains("Get-Process"));
            Assert.Equal(WordBorderStyle.Single, code.Borders.LeftStyle);
            Assert.True(code.Borders.LeftSpace > OfficeLength.Zero);
        }
    }
}
