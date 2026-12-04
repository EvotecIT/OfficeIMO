using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelNativeEditingReadbacks {
    private const string SpreadsheetMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    // A workbook loaded from .xls cannot be saved, so its parts are read through the engine's own markup.
    private static List<string?> SheetNames(ExcelDocument document) {
        var names = new List<string?>();
        foreach (var sheet in document.WorkbookRoot.Child(SpreadsheetMain, "sheets").Children()) names.Add(sheet.Attribute("name"));
        return names;
    }

    private static string? CodeName(ExcelSheet sheet) =>
        sheet.WorksheetPart.Root.Child(SpreadsheetMain, "sheetPr").Attribute("codeName");

    private static string Corpus => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus");

    [Theory]
    [InlineData("xls")]
    [InlineData("xlsb")]
    public void Native_producer_retains_worksheet_order_calculation_and_document_hosts(string extension) {
        string path = Path.Combine(Corpus, "excel-lifecycle-readback." + extension);
        using var document = ExcelDocument.Load(path);
        Assert.Equal(new[] { "b_chart", "b", "lb_chart", "lb", "c_chart", "c", "Info", "cl_chart", "cl", "maquis", "wijn", "All", "Sales Łódź", "Added data" },
            SheetNames(document));
        Assert.Equal(42D, document.GetSheet("Sales Łódź").Cell(1, 1).GetValue<double>());
        Assert.Equal(43D, document.GetSheet("Added data").Cell(2, 1).GetValue<double>());
        Assert.Equal("DataCode1", CodeName(document.GetSheet("Sales Łódź")));
        string? addedCodeName = CodeName(document.GetSheet("Added data"));
        Assert.False(string.IsNullOrEmpty(addedCodeName));
        OfficeVbaProject project;
        if (extension == "xls") {
            var native = LegacyXlsWorkbook.Load(path); Assert.Equal(4, native.ChartSheets.Count);
            var storage = OfficeCompoundStorage.Extract(native.SourceCompoundFile!, "_VBA_PROJECT_CUR");
            project = OfficeVbaProject.Load(OfficeCompoundFileWriter.Rewrite(storage, new Dictionary<string, byte[]>()));
        } else { Assert.Equal(4, ExcelPartRef.ChartsheetParts(document).Count()); project = document.ReadVbaProject()!; }
        Assert.DoesNotContain(project.Modules, module => module.Name == "DataCode2");
        Assert.Contains(project.Modules, module => module.Name == "DataCode1");
        Assert.Contains(project.Modules, module => module.Name == addedCodeName && module.Kind == OfficeVbaModuleKind.Document);
    }

    [Theory]
    [InlineData("xls")]
    [InlineData("xlsb")]
    public void Native_producer_recognizes_multicell_array_after_cache_clear(string extension) {
        using var document = ExcelDocument.Load(Path.Combine(Corpus, "excel-array-readback." + extension));
        var sheet = document.Sheets[0];
        Assert.Equal(5D, sheet.Cell(1, 2).GetValue<double>()); Assert.Equal(5D, sheet.Cell(2, 2).GetValue<double>());
        var owner = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "B1");
        Assert.Equal(ExcelFormulaKind.Array, owner.CellFormula?.FormulaType);
        Assert.Equal("B1:B2", owner.CellFormula?.Reference); Assert.Equal("SUM(A1:A2)", owner.CellFormula?.Text);
        Assert.True(sheet.Cell(2, 2).GetStyle().Bold);
    }
}
