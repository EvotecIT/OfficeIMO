using System.Runtime.CompilerServices;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ExcelStylesheetTransactionTests {
    [Fact]
    public void RepeatedGradientAndHyperlinkDerivationsOnlyRetainPublishedStyles() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        _ = document.Inspect();
        OfficeColor start = OfficeColor.Parse("#284060");
        OfficeColor end = OfficeColor.Parse("#ABCDEF");

        ApplyStyles(1);
        int publishedNodes = document.EditCellStyles(styles => styles.Root.Tree!.NodeCount);
        for (int row = 2; row <= 32; row++) ApplyStyles(row);
        Assert.Equal(publishedNodes, document.EditCellStyles(styles => styles.Root.Tree!.NodeCount));

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        ExcelSheet result = reopened.Sheets[0];
        ExcelCellStyleInfo firstGradient = result.Cell(1, 1).GetStyle();
        ExcelCellStyleInfo lastGradient = result.Cell(32, 1).GetStyle();
        Assert.Equal(firstGradient.StyleIndex, lastGradient.StyleIndex);
        Assert.Equal("FF284060", lastGradient.FillGradientStartColorArgb);
        Assert.Equal("FFABCDEF", lastGradient.FillGradientEndColorArgb);
        ExcelCellStyleInfo lastLink = result.Cell(32, 2).GetStyle();
        Assert.Equal(result.Cell(1, 2).GetStyle().StyleIndex, lastLink.StyleIndex);
        Assert.True(lastLink.Underline);
        Assert.Equal("FF0563C1", lastLink.FontColorArgb);

        void ApplyStyles(int row) {
            sheet.Cell(row, 1).SetValue(row).SetGradientFill(start, end);
            sheet.SetInternalLink(row, 2, "A1", display: "Link");
        }
    }

    [Fact]
    public void WorkbookDoesNotRetainEquivalentUninternedFillOperations() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        _ = document.Inspect();
        OfficeColor color = OfficeColor.Parse("#70A321");
        WeakReference<ExcelStyleOperation> operation = document.EditCellStyles(styles => DeriveUninternedFill(styles, color));
        for (int row = 1; row <= 32; row++) sheet.Cell(row, 1).SetValue(row).SetFillColor(color);

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        Assert.False(operation.TryGetTarget(out _));

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        ExcelSheet result = reopened.Sheets[0];
        ExcelCellStyleInfo last = result.Cell(32, 1).GetStyle();
        Assert.Equal(result.Cell(1, 1).GetStyle().StyleIndex, last.StyleIndex);
        Assert.Equal("FF70A321", last.FillColorArgb);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference<ExcelStyleOperation> DeriveUninternedFill(ExcelStylesheet styles, OfficeColor color) {
        ExcelStyleOperation cached = ExcelStyleOperation.Fill(new ExcelStyleColor("rgb", color.ToArgbHex()), color);
        styles.ApplyCellStyle(0U, cached);
        // A miss after saturation produces the same operation value with a new object identity.
        var uninterned = new ExcelStyleOperation(cached.DerivationKey, color);
        styles.ApplyCellStyle(0U, uninterned);
        return new WeakReference<ExcelStyleOperation>(uninterned);
    }

    [Fact]
    public void ReopenedGradientDerivationReusesTheStyleOfACommentedFormat() {
        using var input = CreateWorkbook(styles => {
            var format = styles.Element(Spreadsheet + "cellXfs")!.Element(Spreadsheet + "xf")!;
            format.Add(new XComment("Original formatting"));
        });
        OfficeColor start = OfficeColor.Parse("#284060");
        OfficeColor end = OfficeColor.Parse("#ABCDEF");

        byte[] firstSave;
        using (ExcelDocument document = ExcelDocument.Load(input)) {
            document.Sheets[0].Cell(2, 1).SetValue(2).SetGradientFill(start, end);
            firstSave = document.ToBytes();
        }

        byte[] secondSave;
        using (ExcelDocument document = ExcelDocument.Load(new MemoryStream(firstSave))) {
            document.Sheets[0].Cell(3, 1).SetValue(3).SetGradientFill(start, end);
            secondSave = document.ToBytes();
        }

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(secondSave));
        ExcelSheet sheet = reopened.Sheets[0];
        ExcelCellStyleInfo secondGradient = sheet.Cell(3, 1).GetStyle();
        Assert.Equal("FF284060", secondGradient.FillGradientStartColorArgb);
        Assert.Equal(sheet.Cell(2, 1).GetStyle().StyleIndex, secondGradient.StyleIndex);
    }
}
