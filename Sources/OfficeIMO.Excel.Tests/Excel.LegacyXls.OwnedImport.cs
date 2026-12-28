using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void LegacyXls_PlainWorksheetLoadsAndSavesAsXlsxThroughOwnedParts() {
        using var stream = new MemoryStream(CreateMinimalLegacyXlsCompound());
        using var document = ExcelDocument.Load(stream);

        Assert.Equal(ExcelFileFormat.Xls, document.SourceFormat);
        Assert.Empty(document.DeferredPackageOpenings);
        ExcelSheet sheet = Assert.Single(document.Sheets);
        Assert.True(sheet.TryGetCellText(1, 1, out string? text));
        Assert.Equal("Name", text);
        Assert.True(sheet.TryGetCellText(2, 2, out string? number));
        Assert.Equal("42", number);
        Assert.False(sheet.TryGetCellText(1, (1 << 15) + 1, out _));
        Assert.Empty(document.DeferredPackageOpenings);

        using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
        Assert.True(reopened.Sheets[0].TryGetCellText(2, 2, out string? saved));
        Assert.Equal(number, saved);
        Assert.Empty(document.DeferredPackageOpenings);
    }

    [Fact]
    public void LegacyXls_OwnedWorksheetReadsAndExportsNegativeZeroAsZero() {
        double negativeZero = BitConverter.Int64BitsToDouble(long.MinValue);
        byte[] workbook = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream(number: negativeZero);
        using var stream = new MemoryStream(LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(workbook));
        using var document = ExcelDocument.Load(stream);

        Assert.True(Assert.Single(document.Sheets).TryGetCellText(2, 2, out string? text));
        Assert.Equal("0", text);

        using var output = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }));
        using var archive = new ZipArchive(output, ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XElement cell = Assert.Single(XDocument.Load(part).Descendants(spreadsheet + "c"), cell => (string?)cell.Attribute("r") == "B2");
        Assert.Equal("0", (string?)cell.Element(spreadsheet + "v"));
        Assert.Empty(document.DeferredPackageOpenings);
    }

    [Theory]
    [InlineData("Before\u0001After", false)]
    [InlineData("First\nSecond", true)]
    public void LegacyXls_OwnedWorksheetKeepsTextAndWrapping(string value, bool wrap) {
        byte[] workbook = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream(value);
        using var stream = new MemoryStream(LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(workbook));
        using var document = ExcelDocument.Load(stream);

        Assert.True(document.Sheets[0].TryGetCellText(1, 1, out string? text));
        Assert.Equal(value, text);
        using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
        Assert.Empty(document.DeferredPackageOpenings);
        Assert.True(reopened.Sheets[0].TryGetCellText(1, 1, out string? saved));
        Assert.Equal(value, saved);
        Assert.Equal(wrap, reopened.Sheets[0].Cell(1, 1).GetStyle().WrapText);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyXls_MalformedBoundSheetDoesNotLoseDeferredEdits(bool invalidName) {
        byte[] workbook = LegacyXlsTestWorkbookBuilder.CreateWorkbookWithBrokenBoundSheet(invalidName, includeValue: true);
        using var stream = new MemoryStream(LegacyXlsCompoundTestBuilder.CreateMiniStreamWorkbookCompoundFile(workbook));
        using var document = ExcelDocument.Load(stream);
        Assert.Empty(document.DeferredPackageOpenings);
        document.Sheets[0].Cell(1, 1).Value(73);

        // Write the workbook once before the native save needs its preservation baseline.
        Assert.NotEmpty(document.ToBytes());
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report });
        using var reopened = ExcelDocument.Load(new MemoryStream(saved));
        Assert.True(reopened.Sheets[0].TryGetCellText(1, 1, out string? text));
        Assert.Equal("73", text);
    }

    [Fact]
    public void LegacyXls_OpeningKeepsPlainAndStyledBlankCellsCompact() {
        using var seed = ExcelDocument.Create();
        ExcelSheet data = seed.AddSheet("Data");
        for (int row = 1; row <= 50; row++) {
            data.Cell(row, 1).Value("Text " + row);
            data.Cell(row, 2).Value(row * 1.5D);
            data.Cell(row, 3).SetFillColor(OfficeColor.FromRgb(255, 0, 0));
        }

        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.All(document.Sheets[0].GetOrCreateSheetData().Rows, row => {
            Assert.Equal(3, row.CompactCount);
            Assert.False(row.HasMarkupCellsOrFormulas);
        });
        document.Sheets[0].Cell(7, 2).Value(8D);
        using var saved = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        for (int row = 1; row <= 50; row++) {
            Assert.Equal("Text " + row, saved.Sheets[0].Cell(row, 1).GetValue<string>());
            Assert.Equal(row == 7 ? 8D : row * 1.5D, saved.Sheets[0].Cell(row, 2).GetValue<double>());
            Assert.Equal("FFFF0000", saved.Sheets[0].Cell(row, 3).GetStyle().FillColorArgb);
        }
    }
}
