using OfficeIMO.Excel;
using OfficeIMO.IWork;
using OfficeIMO.Word;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public void Numbers_columns_are_as_wide_in_Excel() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Width", 1, 1, 1d, defaultColumnWidth: 73d)
        });

        using var result = IWorkDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel();

        Assert.False(result.IsVisualFallback);
        var sheet = result.Value.Sheets[0];
        // 73 points are 97.3 pixels, and Excel shows whole pixels.
        Assert.Equal(OfficeLength.Pixels(97), sheet.DefaultColumnWidth!.Value.ToLength(sheet));
    }

    [Fact]
    public void Numbers_column_widths_below_a_hundredth_of_a_character_stay_editable() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Width", 1, 1, 1d, defaultColumnWidth: 0.0225d)
        });

        using var result = IWorkDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel();

        Assert.False(result.IsVisualFallback);
        var sheet = result.Value.Sheets[0];
        Assert.InRange(sheet.DefaultColumnWidth!.Value.ToCharacters(sheet), 0.003d, 0.005d);
    }

    [Fact]
    public void Covered_merge_cells_report_materialized_content() {
        var merge = new IWorkTableMergeRange(1, 1, 1, 2);
        var anchorOnly = new IWorkTable("Anchor", 1, 2, new[] {
            new IWorkTableCell(1, 1, IWorkCellKind.Number, 1d)
        }, mergedRanges: new[] { merge });
        var populatedCoveredCell = new IWorkTable("Covered", 1, 2, new[] {
            new IWorkTableCell(1, 1, IWorkCellKind.Number, 1d),
            new IWorkTableCell(1, 2, IWorkCellKind.Number, 2d)
        }, mergedRanges: new[] { merge });

        Assert.False(anchorOnly.HasPopulatedCoveredMergeCells());
        Assert.True(populatedCoveredCell.HasPopulatedCoveredMergeCells());
    }
}
