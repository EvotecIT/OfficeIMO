using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTurnedPageTableTests {
    [Theory]
    [MemberData(nameof(PdfTurnedPageFixture.Pages), MemberType = typeof(PdfTurnedPageFixture))]
    public void CellStylesComeFromTheirOwnCells(int rotation, string turn) {
        PdfLogicalTable table = Assert.Single(Assert.Single(Read(rotation, turn).Pages).Tables);

        Assert.Equal(new[] { "Region|State|Total", "North|open|12", "South|open|12", "East|open|12" }, table.Rows.Select(row => string.Join("|", row)));
        IReadOnlyList<IReadOnlyList<PdfLogicalTableCellStyle?>> styles = table.CellStyles!;
        Assert.Equal(new OfficeColor?[] { OfficeColor.FromRgb(255, 204, 0), OfficeColor.FromRgb(0, 204, 255), OfficeColor.FromRgb(204, 255, 0) }, styles[0].Select(style => style?.FillColor));
        for (int row = 1; row < 4; row++) {
            Assert.All(styles[row], style => Assert.Null(style?.FillColor));
            // Only the middle cell of the second body row is red, although the rows above and below hold the same word.
            Assert.Equal(row == 2, OfficeColor.FromRgb(255, 0, 0).Equals(styles[row][1]!.TextColor));
        }
        Assert.True(PdfLogicalTableAnalysis.Analyze(table).HasHeaderRow);
    }

    [Theory]
    [MemberData(nameof(PdfTurnedPageFixture.Pages), MemberType = typeof(PdfTurnedPageFixture))]
    public void OnlyTextOutsideTheTableCountsAsOutside(int rotation, string turn) {
        PdfDocumentReadResult result = Read(rotation, turn);

        int prose = result.Pages[0].TextBlocks.Count(block => block.Text.StartsWith("Sales", StringComparison.Ordinal));
        Assert.Equal(prose, PdfLogicalTableAnalysis.AnalyzeExtractionScope(result).NonTableTextBlockCount);
        Assert.Equal(6, prose);
    }

    private static PdfDocumentReadResult Read(int rotation, string turn) => PdfDocument.Load(PdfTurnedPageFixture.Create(rotation, turn)).Read();
}
