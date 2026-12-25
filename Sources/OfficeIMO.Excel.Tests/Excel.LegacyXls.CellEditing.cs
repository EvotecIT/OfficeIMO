using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyCellEditingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Cell_add_delete_type_formula_and_style_changes_keep_native_chart_and_VBA_carriers(bool encryptedSource) {
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xls");
        byte[] originalBytes = File.ReadAllBytes(fixture);
        using var original = new MemoryStream(originalBytes);
        using var source = ExcelDocument.Load(original);
        using var encrypted = new MemoryStream();
        if (encryptedSource) source.SaveEncrypted(encrypted, "test-password", ExcelFileFormat.Xls);
        using var document = encryptedSource ? ExcelDocument.LoadEncrypted(encrypted, "test-password") : ExcelDocument.Load(new MemoryStream(originalBytes));
        var sheet = document.Sheets[0];
        string deletedAddress = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).First(cell => cell.Reference != "A1" && cell.CellFormula == null).Reference!;
        ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == deletedAddress).Remove();
        sheet.Cell(1, 1).Value(3.141592653589793D);
        sheet.Cell(200, 3).Value(true);
        sheet.Cell(201, 3).Value("Added Unicode Łódź value");
        sheet.Cell(200, 4).Formula("1+2");
        sheet.Calculate();
        sheet.Cell(201, 3).Bold();
        sheet.Cell(202, 3).Value("removed cell");
        ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "C202").Remove();
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal(3.141592653589793D, reloaded.Sheets[0].Cell(1, 1).GetValue<double>());
        Assert.True(reloaded.Sheets[0].Cell(200, 3).GetValue<bool>());
        Assert.Equal("Added Unicode Łódź value", reloaded.Sheets[0].Cell(201, 3).GetValue<string>());
        Assert.True(reloaded.Sheets[0].Cell(201, 3).GetStyle().Bold);
        Assert.Equal("1+2", ExcelWorksheetScan.Cells(reloaded.Sheets[0].GetOrCreateSheetData()).Single(cell => cell.Reference == "D200").CellFormula?.Text);
        Assert.DoesNotContain(ExcelWorksheetScan.Cells(reloaded.Sheets[0].GetOrCreateSheetData()), cell => cell.Reference == "C202" || cell.Reference == deletedAddress);
        Assert.Equal(4, reloaded.LegacyXlsChartSheets.Count);
        Assert.True(OfficeCompoundFileReader.TryRead(originalBytes, out OfficeCompoundFile? before, out string? error), error);
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? after, out error), error);
        foreach (var stream in before!.Streams.Where(item => item.Key != "Workbook")) Assert.Equal(stream.Value, after!.Streams[stream.Key]);
        var oldRecords = BiffRecordReader.ReadRecords(before.Streams["Workbook"], new());
        var newRecords = BiffRecordReader.ReadRecords(after!.Streams["Workbook"], new());
        foreach (ushort type in new ushort[] { 0x0031, 0x00e0 })
            Assert.Equal(oldRecords.Where(record => record.Type == type).Select(record => record.Payload),
                newRecords.Where(record => record.Type == type).Take(oldRecords.Count(record => record.Type == type)).Select(record => record.Payload));
    }
    [Fact]
    public void Repeated_native_load_edit_save_cycles_reuse_existing_format_records() {
        using var seed = ExcelDocument.Create(); seed.AddSheet("Data").Cell(1, 1).Value("Native format reuse");
        byte[] bytes = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }); int firstCount = 0, firstReferences = 0, firstBooks = 0;
        for (int iteration = 0; iteration < 5; iteration++) {
            using var document = ExcelDocument.Load(new MemoryStream(bytes));
            document.Sheets[0].Cell(200 + iteration, 1).Value(3.141592653589793D);
            document.Sheets[0].Cell(200 + iteration, 2).Formula("'Data'!A" + (200 + iteration) + "+1");
            document.Sheets[0].Calculate();
            bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            int count = LegacyXlsWorkbook.Load(new MemoryStream(bytes)).CellFormats.Count;
            Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out _));
            var records = BiffRecordReader.ReadRecords(compound!.Streams["Workbook"], new());
            int references = records.Where(record => record.Type == 0x0017).Sum(record => (int)BiffRecordReader.ReadUInt16(record.Payload, 0));
            int books = records.Count(record => record.Type == 0x01ae);
            if (iteration == 0) { firstCount = count; firstReferences = references; firstBooks = books; }
            else { Assert.Equal(firstCount, count); Assert.Equal(firstReferences, references); Assert.Equal(firstBooks, books); }
            using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
            Assert.Equal(3.141592653589793D, loaded.Sheets[0].Cell(200 + iteration, 1).GetValue<double>());
        }
    }
    [Fact]
    public void Rows_added_by_an_edit_get_the_default_height_of_the_sheet() {
        using var seed = ExcelDocument.Create(); seed.AddSheet("Data").Cell(1, 1).Value("First");
        using var document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        document.Sheets[0].Cell(5, 1).Value("Added");
        Assert.True(OfficeCompoundFileReader.TryRead(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }), out OfficeCompoundFile? compound, out _));
        var rows = BiffRecordReader.ReadRecords(compound!.Streams["Workbook"], new()).Where(record => record.Type == 0x0208);
        Assert.Equal(new[] { 300, 300 }, rows.Select(record => (int)BiffRecordReader.ReadUInt16(record.Payload, 6)));
    }
    [Fact]
    public void New_RGB_styles_reuse_only_unreferenced_native_palette_slots() {
        using var seed = ExcelDocument.Create(); var sheet = seed.AddSheet("Data");
        sheet.Cell(1, 1).Value("Original"); sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#ABCDEF"));
        byte[] bytes = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        for (int iteration = 0; iteration < 3; iteration++) {
            using var document = ExcelDocument.Load(new MemoryStream(bytes));
            document.Sheets[0].Cell(2, 1).Value("New color");
            document.Sheets[0].Cell(2, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#123456"));
            document.Sheets[0].Cell(2, 1).Color(global::OfficeIMO.OfficeColor.Parse("#654321"));
            bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            using var loaded = ExcelDocument.Load(new MemoryStream(bytes));
            Assert.Equal("FFABCDEF", loaded.Sheets[0].Cell(1, 1).GetStyle().FillColorArgb);
            Assert.Equal("FF123456", loaded.Sheets[0].Cell(2, 1).GetStyle().FillColorArgb);
            Assert.Equal("FF654321", loaded.Sheets[0].Cell(2, 1).GetStyle().FontColorArgb);
        }
    }

}
