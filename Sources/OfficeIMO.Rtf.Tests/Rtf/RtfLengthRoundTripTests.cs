using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfLengthRoundTripTests {
    [Fact]
    public void NullableSettersValidateExplicitValuesAndClearDirectFormatting() {
        using var document = RtfDocument.Create();
        RtfRun run = document.AddParagraph().AddText("Example").FontSize(OfficeLength.Points(12)).Kerning(OfficeLength.Points(2));
        Assert.Throws<ArgumentOutOfRangeException>(() => run.FontSize(OfficeLength.Zero));
        Assert.Throws<ArgumentOutOfRangeException>(() => run.Kerning(OfficeLength.Points(-1)));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.Settings.UnicodeSkipCount(-1));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.Settings.DefaultTabWidth(OfficeLength.Points(-1)));
        run.FontSize(null).Kerning(OfficeLength.Zero);
        document.Settings.UnicodeSkipCount(1).UnicodeSkipCount(null);
        Assert.Null(run.FontSize);
        Assert.Null(run.Kerning);
        Assert.Null(document.Settings.UnicodeSkipCount);
    }

    [Fact]
    public void LengthsLineSpacingAndTableWidthsSurviveWritingAndReading() {
        RtfDocument document = RtfDocument.Create();
        document.PageSetup.PaperSize(OfficeLength.Inches(8.5), OfficeLength.Inches(11))
            .Margins(OfficeLength.Inches(1), OfficeLength.Centimeters(2.54), OfficeLength.Points(54), OfficeLength.Points(36.5));
        RtfParagraph paragraph = document.AddParagraph()
            .Indentation(indentStart: OfficeLength.Points(36), firstLineIndent: OfficeLength.Points(-18))
            .ParagraphSpacing(before: OfficeLength.Points(6), after: OfficeLength.Points(12.25));
        paragraph.LineSpacing = RtfLineSpacing.Exact(OfficeLength.Points(15));
        paragraph.AddTabStop(OfficeLength.Inches(1.25));
        paragraph.AddText("Text")
            .FontSize(OfficeLength.Points(10.5))
            .CharacterSpacing(OfficeLength.Points(1.5))
            .Kerning(OfficeLength.Points(8));
        RtfParagraph multiple = document.AddParagraph("Multiple");
        multiple.LineSpacing = RtfLineSpacing.Multiple(1.5);
        RtfTableRow row = document.AddTable(1, 1).Rows[0];
        row.PreferredWidth = RtfTableWidth.Percent(75);
        row.Cells[0].PreferredWidth = RtfTableWidth.Length(OfficeLength.Inches(2));

        using RtfDocument read = RtfDocument.Parse(document.ToRtf());

        Assert.Equal(OfficeLength.Inches(8.5), read.PageSetup.PaperWidth);
        Assert.Equal(OfficeLength.Inches(11), read.PageSetup.PaperHeight);
        Assert.Equal(OfficeLength.Inches(1), read.PageSetup.Margins.Left);
        Assert.Equal(OfficeLength.Inches(1), read.PageSetup.Margins.Right);
        Assert.Equal(OfficeLength.Points(54), read.PageSetup.Margins.Top);
        Assert.Equal(OfficeLength.Points(36.5), read.PageSetup.Margins.Bottom);
        RtfParagraph readParagraph = read.Paragraphs[0];
        Assert.Equal(OfficeLength.Points(36), readParagraph.IndentStart);
        Assert.Equal(OfficeLength.Points(-18), readParagraph.FirstLineIndent);
        Assert.Equal(OfficeLength.Points(6), readParagraph.SpacingBefore);
        Assert.Equal(OfficeLength.Points(12.25), readParagraph.SpacingAfter);
        Assert.Equal(RtfLineSpacing.Exact(OfficeLength.Points(15)), readParagraph.LineSpacing);
        Assert.Equal(OfficeLength.Inches(1.25), Assert.Single(readParagraph.TabStops).Position);
        RtfRun run = Assert.Single(readParagraph.Runs);
        Assert.Equal(OfficeLength.Points(10.5), run.FontSize);
        Assert.Equal(OfficeLength.Points(1.5), run.CharacterSpacing);
        Assert.Equal(OfficeLength.Points(8), run.Kerning);
        Assert.Equal(RtfLineSpacing.Multiple(1.5), read.Paragraphs[1].LineSpacing);
        RtfTableRow readRow = read.Blocks.OfType<RtfTable>().Single().Rows[0];
        Assert.Equal(RtfTableWidth.Percent(75), readRow.PreferredWidth);
        Assert.Equal(RtfTableWidth.Length(OfficeLength.Inches(2)), readRow.Cells[0].PreferredWidth);
    }
}
