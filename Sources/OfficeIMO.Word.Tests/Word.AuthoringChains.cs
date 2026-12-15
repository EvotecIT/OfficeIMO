using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordAuthoringChainsTests {
    [Fact]
    public void TypographyAndThemeColorPersistThroughTheRunHandle() {
        using var document = WordDocument.Create();
        var run = document.AddParagraph("Styled");
        Assert.Same(run, run.Bold().Italic().UnderlineStyle(OfficeTextDecorationStyle.Double)
            .Strikethrough().Strikethrough(false).DoubleStrikethrough()
            .Superscript().Subscript().FontFamily("Aptos")
            .FontSize(OfficeLength.Points(13)).Color(OfficeColor.Accent3)
            .Alignment(OfficeAlignment.Center));

        byte[] bytes = document.ToBytes();
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        W.RunProperties native = package.MainDocumentPart!.Document!.Descendants<W.RunProperties>().Single();
        Assert.True(native.Bold != null && native.Italic != null);
        Assert.Null(native.Strike);
        Assert.NotNull(native.DoubleStrike);
        Assert.Equal(W.UnderlineValues.Double, native.Underline!.Val!.Value);
        Assert.Equal(W.VerticalPositionValues.Subscript, native.VerticalTextAlignment!.Val!.Value);
        Assert.Equal(W.ThemeColorValues.Accent3, native.Color!.ThemeColor!.Value);
        using var loaded = WordDocument.Load(new MemoryStream(bytes));
        var actual = loaded.Paragraphs.Single();
        Assert.Equal(OfficeColor.Accent3, actual.Color);
        Assert.True(actual.DoubleStrikethrough);
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(OfficeLength.Points(13), actual.FontSize);
        Assert.Equal(OfficeAlignment.Center, actual.Alignment);
    }

    [Fact]
    public void BulkRowsAndTableConfigurationKeepTheTableAndRowHandles() {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 2);
        var added = table.AddRows(2, 2);
        added[0].Cells[0].Paragraphs[0].Text = "Added row";
        Assert.Same(table, table.AutoFitToContents().AutoFitToWindow().FixedWidth(80)
            .WidthPercentage(75).ColumnWidthsPercentage(40, 60).DistributeColumnsEvenly());
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var actual = loaded.Tables.Single();
        Assert.Equal(3, actual.RowCount);
        Assert.All(actual.Rows, row => Assert.Equal(2, row.Cells.Count));
        Assert.Equal("Added row", actual.Rows[1].Cells[0].Paragraphs[0].Text);
    }
}
