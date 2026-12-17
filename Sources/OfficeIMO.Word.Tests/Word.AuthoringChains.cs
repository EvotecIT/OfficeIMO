using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordAuthoringChainsTests {
    [Fact]
    public void TableAlignmentAndNamedThemeRolesSurviveWordSerialization() {
        using var document = WordDocument.Create();
        var roles = new[] { OfficeColor.Background2, OfficeColor.Hyperlink, OfficeColor.FollowedHyperlink };
        foreach (var role in roles) document.AddParagraph("Color").Color = role;
        var options = new OfficeTableOptions { Alignments = { OfficeAlignment.Distribute } };
        document.AddTable(new IReadOnlyList<string>[] { new[] { "Title" } }, options);
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(roles, loaded.Paragraphs.Where(run => run.Text == "Color").Select(run => run.Color!.Value).ToArray());
        var cell = Assert.Single(loaded.Tables).Rows[0].Cells[0];
        Assert.Equal(OfficeAlignment.Distribute, cell.Paragraphs[0].Alignment);
    }

    [Fact]
    public void TypographyAndThemeColorPersistThroughTheRunHandle() {
        using var document = WordDocument.Create();
        var run = document.AddParagraph("Styled");
        Assert.Same(run, run.Bold(value: true).Italic(value: true).UnderlineStyle(OfficeTextDecorationStyle.Double).Underline(value: true)
            .Strikethrough(value: true).StrikethroughStyle(OfficeTextDecorationStyle.Double)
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
        Assert.Equal(OfficeTextDecorationStyle.Double, actual.StrikethroughStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, actual.EffectiveFormatting.StrikethroughStyle);
        Assert.True(actual.EffectiveFormatting.Strikethrough);
        WordFormattedRun projected = Assert.Single(actual.GetFormattedRuns());
        Assert.True(projected.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Double, projected.StrikethroughStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, projected.UnderlineStyle);
        actual.Underline = false;
        Assert.Equal(OfficeTextDecorationStyle.None, actual.UnderlineStyle);
        actual.UnderlineStyle = null;
        Assert.Null(actual.UnderlineStyle);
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
