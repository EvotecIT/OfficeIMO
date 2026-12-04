using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyStructureEditingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Adding_empty_worksheets_preserves_row_and_column_layout_styles(bool explicitStyle) {
        using var seed = ExcelDocument.Create();
        var original = seed.AddSheet("Original");
        original.Cell(1, 1).SetValue(42);
        original.Cell(1, 1).SetNumberFormat("0.000");
        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        uint style = explicitStyle
            ? ExcelWorksheetScan.Cells(document.Sheets[0].GetOrCreateSheetData()).Single().StyleIndex!.Value : 0U;
        var added = document.AddSheet("Layout only");
        added.SetColumnWidth(2, ExcelColumnWidth.Characters(12.5));
        added.SetRowHeight(3, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(21)));
        using ExcelDocument? styled = explicitStyle
            ? SdkMarkupEdits.EditWorksheetAndLoad(document, added.Name,
                worksheet => worksheet.GetFirstChild<Columns>()!.Elements<Column>().Single().Style = style)
            : null;
        ExcelDocument edited = styled ?? document;
        if (explicitStyle) {
            var row = Assert.Single(edited.GetSheet("Layout only").GetOrCreateSheetData().Rows);
            row.StyleIndex = style;
            row.CustomFormat = true;
        }
        using var loaded = ExcelDocument.Load(new MemoryStream(edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        var result = loaded.GetSheet("Layout only");
        Assert.Equal(12.5, Assert.Single(result.GetColumnDefinitions()).Width?.CharacterCount);
        Assert.Equal(21, Assert.Single(result.GetRowDefinitions()).Height?.PhysicalLength?.ToPoints());
        var native = LegacyXlsWorkbook.Load(edited.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        var layout = native.Worksheets.Single(sheet => sheet.Name == "Layout only");
        Assert.Empty(layout.Cells);
        if (explicitStyle) {
            Assert.Equal("0.000", native.CellFormats[Assert.Single(layout.Columns).StyleIndex!.Value].NumberFormatCode);
            Assert.Equal("0.000", native.CellFormats[Assert.Single(layout.Rows).StyleIndex!.Value].NumberFormatCode);
        }
    }

    [Fact]
    public void Native_save_as_keeps_following_saves_on_the_selected_destination() {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO-Xls-Association-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string originalPath = Path.Combine(root, "original.xls"), target = Path.Combine(root, "edited.xls");
        try {
            using var seed = ExcelDocument.Create(); seed.AddSheet("Data").Cell(1, 1).SetValue("Original");
            byte[] original = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }); File.WriteAllBytes(originalPath, original);
            using (var document = ExcelDocument.Load(originalPath)) {
                document.Sheets[0].Cell(1, 1).SetValue("First edit"); document.Save(target);
                Assert.Equal(target, document.FilePath);
                document.Sheets[0].Cell(1, 1).SetValue("Second edit"); document.Save();
            }
            Assert.Equal(original, File.ReadAllBytes(originalPath));
            using var loaded = ExcelDocument.Load(target);
            Assert.Equal("Second edit", loaded.Sheets[0].Cell(1, 1).GetValue<string>());
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Worksheet_lifecycle_keeps_chart_carriers_and_reconciles_VBA_document_modules(bool encryptedSource) {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xls");
        byte[] original = File.ReadAllBytes(path);
        using var seed = ExcelDocument.Load(new MemoryStream(original));
        using var encrypted = new MemoryStream();
        if (encryptedSource) seed.SaveEncrypted(encrypted, "test-password", ExcelFileFormat.Xls);
        using var document = encryptedSource ? ExcelDocument.LoadEncrypted(encrypted, "test-password") : ExcelDocument.Load(new MemoryStream(original));
        string removedName = document.Sheets[1].Name;
        var model = LegacyXlsWorkbook.Load(new MemoryStream(original));
        string? removedCodeName = model.Worksheets.Single(sheet => sheet.Name == removedName).CodeName;
        var retained = document.Sheets[0]; retained.Name = "Sales Łódź"; retained.Cell(1, 1).SetValue(42D);
        document.ReorderWorksheet(retained, WorkbookSheetEntryCount(document) - 1);
        document.RemoveWorksheet(removedName);
        var added = document.AddSheet("Added data");
        added.Cell(1, 1).SetValue("New worksheet host");
        added.Cell(2, 1).SetFormula("'Sales Łódź'!A1+1"); added.RecalculateSupportedFormulas();
        byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(document.Sheets.Select(sheet => sheet.Name), loaded.Sheets.Select(sheet => sheet.Name));
        Assert.Equal(4, loaded.LegacyXlsChartSheets.Count);
        Assert.Equal(42D, loaded.GetSheet("Sales Łódź").Cell(1, 1).GetValue<double>());
        Assert.Equal(43D, loaded.GetSheet("Added data").Cell(2, 1).GetValue<double>());
        var result = LegacyXlsWorkbook.Load(new MemoryStream(bytes));
        string? addedCodeName = result.Worksheets.Single(sheet => sheet.Name == "Added data").CodeName;
        // A workbook loaded from .xls with a VBA project cannot be saved as .xlsx, so its markup is read in place.
        foreach (var native in result.Worksheets)
            Assert.Equal(native.CodeName, WorksheetCodeName(loaded.GetSheet(native.Name)));
        if (result.Windows.Count > 0) Assert.Equal(result.Windows[0].ActiveSheetIndex.ToString(System.Globalization.CultureInfo.InvariantCulture), FirstWorkbookViewActiveTab(loaded) ?? "0");

        Assert.False(string.IsNullOrEmpty(addedCodeName));
        Assert.Equal(addedCodeName, WorksheetCodeName(document.GetSheet("Added data")));
        document.GetSheet("Added data").Cell(3, 1).SetValue("Second native save");
        using var secondSave = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.Equal("Second native save", secondSave.GetSheet("Added data").Cell(3, 1).GetValue<string>());
        Assert.Equal(addedCodeName, WorksheetCodeName(secondSave.GetSheet("Added data")));
        Assert.True(OfficeCompoundFileReader.TryRead(original, out OfficeCompoundFile? before, out string? error), error);
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? after, out error), error);
        var beforeProject = ReadProject(before!); var afterProject = ReadProject(after!);
        Assert.DoesNotContain(afterProject.Modules, module => module.Name == removedCodeName);
        Assert.Contains(afterProject.Modules, module => module.Name == addedCodeName && module.Kind == OfficeVbaModuleKind.Document
            && module.Source.Contains("00020820-0000-0000-C000-000000000046"));
        foreach (var module in beforeProject.Modules.Where(module => module.Name != removedCodeName))
            Assert.Equal(module.Source, afterProject.GetModule(module.Name).Source);
    }

    [Fact]
    public void Reordering_keeps_local_names_attached_and_removing_a_named_sheet_does_not_retarget_name_tokens() {
        using var seed = ExcelDocument.Create();
        var first = seed.AddSheet("First"); first.Cell(1, 1).SetValue(10);
        var second = seed.AddSheet("Second"); second.Cell(1, 1).SetValue(20);
        var third = seed.AddSheet("Third"); third.Cell(1, 1).SetValue(30);
        seed.SetNamedRange("FirstLocal", "A1", first, save: false);
        seed.SetNamedRange("SecondLocal", "A1", second, save: false);
        seed.SetNamedRange("GlobalThird", "'Third'!A1", save: false);
        third.Cell(2, 1).SetFormula("GlobalThird+1"); third.RecalculateSupportedFormulas();
        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        document.ReorderWorksheet("Second", 0);
        Assert.Equal(0U, document.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>().Single(name => name.Name == "SecondLocal").LocalSheetId?.Value);
        document.RemoveWorksheet("First");
        byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(new[] { "Second", "Third" }, loaded.Sheets.Select(sheet => sheet.Name));
        DefinedNames loadedNames = loaded.SdkWorkbookPart().Workbook.DefinedNames!;
        Assert.DoesNotContain(loadedNames.Elements<DefinedName>(), name => name.Name == "FirstLocal");
        Assert.Equal(0U, loadedNames.Elements<DefinedName>().Single(name => name.Name == "SecondLocal").LocalSheetId?.Value);
        Assert.Equal("GlobalThird+1", loaded.GetSheet("Third").TryGetExistingCell(2, 1)?.CellFormula?.Text);
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void Renaming_a_native_sheet_keeps_internal_hyperlinks_pointing_at_it(ExcelFileFormat format) {
        using var seed = ExcelDocument.Create(); var links = seed.AddSheet("Links"); var target = seed.AddSheet("Target");
        target.Cell(2, 2).SetValue("Destination"); links.SetInternalLink(1, 1, target, "B2", "Jump", style: false);
        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(format)));
        document.GetSheet("Target").Name = "Sales Łódź";
        byte[] bytes = document.ToBytes(format);
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        var link = Assert.Single(loaded.GetSheet("Links").SdkWorksheetPart().Worksheet!.Descendants<Hyperlink>());
        Assert.Equal("'Sales Łódź'!B2", link.Location?.Value);
        document.GetSheet("Links").Cell(2, 1).SetValue("Second save");
        using var second = ExcelDocument.Load(new MemoryStream(document.ToBytes(format)));
        Assert.Equal(link.Location?.Value, Assert.Single(second.GetSheet("Links").SdkWorksheetPart().Worksheet!.Descendants<Hyperlink>()).Location?.Value);
    }

    private static OfficeVbaProject ReadProject(OfficeCompoundFile source) {
        var storage = OfficeCompoundStorage.Extract(source, "_VBA_PROJECT_CUR");
        return OfficeVbaProject.Load(OfficeCompoundFileWriter.Rewrite(storage, new Dictionary<string, byte[]>()));
    }

    private const int SpreadsheetMarkup = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;

    private static int WorkbookSheetEntryCount(ExcelDocument document) =>
        OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document).Root.Child(SpreadsheetMarkup, "sheets").Children(SpreadsheetMarkup, "sheet").Count;

    private static string? WorksheetCodeName(ExcelSheet sheet) {
        var properties = sheet.WorksheetPart.Root.Child(SpreadsheetMarkup, "sheetPr");
        return properties.Exists ? properties.Attribute("codeName") : null;
    }

    private static string? FirstWorkbookViewActiveTab(ExcelDocument document) {
        var views = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document).Root.Child(SpreadsheetMarkup, "bookViews");
        if (!views.Exists) return null;
        var view = views.Children(SpreadsheetMarkup, "workbookView").First();
        return view.Exists ? view.Attribute("activeTab") : null;
    }
}
