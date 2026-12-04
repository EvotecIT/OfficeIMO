using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbStructureEditingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Worksheet_lifecycle_keeps_chart_carriers_and_reconciles_VBA_document_modules(bool encryptedSource) {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        byte[] original = File.ReadAllBytes(path);
        using var seed = ExcelDocument.Load(new MemoryStream(original));
        using var encrypted = new MemoryStream();
        if (encryptedSource) seed.SaveEncrypted(encrypted, "test-password", ExcelFileFormat.Xlsb);
        using var document = encryptedSource ? ExcelDocument.LoadEncrypted(encrypted, "test-password") : ExcelDocument.Load(new MemoryStream(original));
        string removedName = document.Sheets[1].Name;
        string? removedCodeName;
        // Read the code name from a separate XLSX copy so the edited workbook itself is never saved before its XLSB write.
        using (var probe = ExcelDocument.Load(new MemoryStream(original)))
        using (var snapshot = SdkPackageSnapshot.Open(probe.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }))) {
            removedCodeName = snapshot.Worksheet(removedName).Worksheet!.SheetProperties?.CodeName?.Value;
        }
        var retained = document.Sheets[0]; retained.Name = "Sales Łódź"; retained.Cell(1, 1).SetValue(42D);
        document.ReorderWorksheet(retained, document.Sheets.Count - 1);
        document.RemoveWorksheet(removedName);
        var added = document.AddSheet("Added data");
        added.Cell(1, 1).SetValue("New worksheet host");
        added.Cell(2, 1).SetFormula("'Sales Łódź'!A1+1"); added.RecalculateSupportedFormulas();
        byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(document.Sheets.Select(sheet => sheet.Name), loaded.Sheets.Select(sheet => sheet.Name));
        // Inspect an XLSX copy: an unchanged XLSB copy of this macro workbook is not written natively.
        using (var snapshot = SdkPackageSnapshot.Open(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }))) {
            Assert.Equal(4, snapshot.WorkbookPart.ChartsheetParts.Count());
        }
        Assert.Equal(42D, loaded.GetSheet("Sales Łódź").Cell(1, 1).GetValue<double>());
        Assert.Equal(43D, loaded.GetSheet("Added data").Cell(2, 1).GetValue<double>());
        string? addedCodeName;
        using (var snapshot = SdkPackageSnapshot.Open(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }))) {
            addedCodeName = snapshot.Worksheet("Added data").Worksheet!.SheetProperties?.CodeName?.Value;
        }
        Assert.False(string.IsNullOrEmpty(addedCodeName));
        var beforeProject = seed.ReadVbaProject()!; var afterProject = loaded.ReadVbaProject()!;
        Assert.Equal(bytes, document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        var formula = loaded.GetSheet("Added data").TryGetExistingCell(2, 1)?.CellFormula;
        Assert.Equal("'Sales Łódź'!A1+1", formula?.Text);
        Assert.DoesNotContain(afterProject.Modules, module => module.Name == removedCodeName);
        Assert.Contains(afterProject.Modules, module => module.Name == addedCodeName && module.Kind == OfficeVbaModuleKind.Document
            && module.Source.Contains("00020820-0000-0000-C000-000000000046"));
        foreach (var module in beforeProject.Modules.Where(module => module.Name != removedCodeName))
            Assert.Equal(module.Source, afterProject.GetModule(module.Name).Source);
    }

    [Fact]
    public void Removing_named_sheet_keeps_remaining_name_tokens_and_local_scopes_attached() {
        using var seed = ExcelDocument.Create();
        var first = seed.AddSheet("First"); first.Cell(1, 1).SetValue(10);
        var second = seed.AddSheet("Second"); second.Cell(1, 1).SetValue(20);
        var third = seed.AddSheet("Third"); third.Cell(1, 1).SetValue(30);
        seed.SetNamedRange("FirstLocal", "A1", first, save: false);
        seed.SetNamedRange("SecondLocal", "A1", second, save: false);
        seed.SetNamedRange("DeletedTarget", "'First'!A1", save: false);
        seed.SetNamedRange("GlobalThird", "'Third'!A1", save: false);
        using var editable = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        editable.GetSheet("Third").Cell(2, 1).SetFormula("GlobalThird+1"); editable.RecalculateSupportedFormulas();
        using var document = ExcelDocument.Load(new MemoryStream(editable.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        document.ReorderWorksheet("Second", 0); document.RemoveWorksheet("First");
        byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
        Assert.Equal(new[] { "Second", "Third" }, loaded.Sheets.Select(sheet => sheet.Name));
        using var snapshot = SdkPackageSnapshot.Open(loaded);
        DefinedNames definedNames = snapshot.WorkbookPart.Workbook.DefinedNames!;
        Assert.DoesNotContain(definedNames.Elements<DefinedName>(), name => name.Name == "FirstLocal");
        Assert.Equal(0U, definedNames.Elements<DefinedName>().Single(name => name.Name == "SecondLocal").LocalSheetId?.Value);
        Assert.Equal("GlobalThird+1", loaded.GetSheet("Third").TryGetExistingCell(2, 1)?.CellFormula?.Text);
        Assert.Equal(31D, loaded.GetSheet("Third").Cell(2, 1).GetValue<double>());
        Assert.Equal("#REF!", definedNames.Elements<DefinedName>().Single(name => name.Name == "DeletedTarget").Text);
        document.GetSheet("Third").Cell(3, 1).SetValue("second save");
        using var secondSave = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.Equal("second save", secondSave.GetSheet("Third").Cell(3, 1).GetValue<string>());
    }
}
