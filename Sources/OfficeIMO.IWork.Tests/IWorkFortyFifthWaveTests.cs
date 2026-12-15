using OfficeIMO.Excel;
using OfficeIMO.IWork;
using OfficeIMO.Word;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public void Numbers_column_widths_preserve_converted_precision_in_the_excel_owner() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Width", 1, 1, 1d, defaultColumnWidth: 73d)
        });

        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel();

        Assert.False(result.IsVisualFallback);
        var sheet = result.Value.Sheets[0];
        double width = sheet.DefaultColumnWidth!.Value.ToCharacters(sheet);
        Assert.Equal(13.19047619047619d, width, 12);
    }

    [Fact]
    public void Numbers_column_widths_below_a_hundredth_of_a_character_stay_editable() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Width", 1, 1, 1d, defaultColumnWidth: 0.0225d)
        });

        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel();

        Assert.False(result.IsVisualFallback);
        var sheet = result.Value.Sheets[0];
        Assert.Equal(0.0025d, sheet.DefaultColumnWidth!.Value.ToCharacters(sheet), 12);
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
