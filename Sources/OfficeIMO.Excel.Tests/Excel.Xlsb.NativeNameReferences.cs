using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbNativeNameReferencesTests {
    [Fact]
    public void Global_name_token_respects_later_local_shadow_on_its_sheet() {
        var workbook = new XlsbWorkbook(Array.Empty<byte>(), 1024, 1024, 1024);
        workbook.AddDefinedName(new XlsbDefinedName(0, 0, uint.MaxValue, "Rate", Array.Empty<byte>(),
            Array.Empty<byte>(), null, 0, 0));
        byte[] token = { 0x43, 1, 0, 0, 0 };

        Assert.True(XlsbFormulaTextReader.TryRead(token, out string? first, workbook, sheetIndex: 0));
        Assert.Equal("Rate", first);

        workbook.AddDefinedName(new XlsbDefinedName(0, 0, 1, "RATE", Array.Empty<byte>(),
            Array.Empty<byte>(), null, 0, 0));
        Assert.True(XlsbFormulaTextReader.TryRead(token, out string? otherSheet, workbook, sheetIndex: 0));
        Assert.Equal("Rate", otherSheet);
        Assert.True(XlsbFormulaTextReader.TryRead(token, out string? hidden, workbook, sheetIndex: 1));
        Assert.Equal("[0]!Rate", hidden);
    }

    [Fact]
    public void Names_added_changed_and_removed_in_a_loaded_xlsb_keep_formulas_on_the_right_name() {
        using ExcelDocument seed = ExcelDocument.Create();
        ExcelSheet data = seed.AddSheet("Data");
        seed.SetNamedRange("Unused", "'Data'!$C$1", save: false);
        seed.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        seed.SetNamedRange("Total", "'Data'!$A$2", save: false);
        data.Cell(1, 2).Formula("Rate+Total");
        byte[] source = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        Assert.True(loaded.RemoveNamedRange("Unused"));
        loaded.SetNamedRange("Rate", "'Data'!$A$5", save: false);
        loaded.SetNamedRange("Bonus", "'Data'!$A$3:$A$4", save: false);
        loaded.SetNamedRange("Local", "$D$1", loaded["Data"], save: false);
        loaded["Data"].Cell(2, 2).Formula("SUM(Bonus)*Local");
        byte[] edited = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        Assert.Equal("Rate+Total", reloaded["Data"].GetFormulaText(1, 2));
        Assert.Equal("SUM(Bonus)*Local", reloaded["Data"].GetFormulaText(2, 2));
        Assert.Null(reloaded.GetNamedRange("Unused"));
        Assert.Equal("A5:A5", reloaded.GetNamedRange("Rate")!.Address.Replace("$", string.Empty));
        Assert.Equal("A3:A4", reloaded.GetNamedRange("Bonus")!.Address.Replace("$", string.Empty));

        // A name that kept formulas use can't go: their tokens would turn into errors.
        Assert.True(reloaded.RemoveNamedRange("Total"));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Code == "xlsb-write-defined-name" && finding.Message.Contains("Total"));

        // Once the formula that used the name is gone, so can the name be.
        reloaded["Data"].Cell(1, 2).Formula("Rate*2");
        using ExcelDocument last = ExcelDocument.Load(new MemoryStream(reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.Null(last.GetNamedRange("Total"));
        Assert.Equal("Rate*2", last["Data"].GetFormulaText(1, 2));
    }

    [Fact]
    public void A_name_that_falls_back_to_its_source_formula_keeps_the_names_in_it() {
        using ExcelDocument seed = ExcelDocument.Create();
        ExcelSheet data = seed.AddSheet("Data");
        seed.SetNamedRange("BaseRate", "'Data'!$A$1", save: false);
        seed.SetNamedFormula("Alias", "BaseRate*2", save: false);
        seed.SetNamedRange("Last", "'Data'!$A$2", save: false);
        data.Cell(1, 2).Formula("Alias+Last");
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.True(loaded.RemoveNamedRange("BaseRate"));
        loaded.SetNamedFormula("Alias", "_xlfn.LET(_xlpm.x,2)", save: false);
        loaded.SetNamedFormula("Bonus", "BaseRate*3", save: false);
        loaded["Data"].Cell(2, 2).Formula("Last+Bonus");

        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report })));
        Assert.NotNull(saved.GetNamedRange("BaseRate"));
        Assert.Equal("Alias+Last", saved["Data"].GetFormulaText(1, 2));
        Assert.Equal("Last+Bonus", saved["Data"].GetFormulaText(2, 2));
        // Alias still refers to it.
        Assert.True(saved.RemoveNamedRange("BaseRate"));
        Assert.Throws<OfficeConversionException>(() => saved.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
    }

    [Fact]
    public void Renamed_sheets_do_not_hide_which_formulas_were_edited() {
        using ExcelDocument seed = ExcelDocument.Create();
        ExcelSheet data = seed.AddSheet("Data");
        ExcelSheet other = seed.AddSheet("Other");
        seed.SetNamedRange("Rate", "'Data'!$A$1", save: false);
        seed.SetNamedRange("Total", "'Data'!$A$2", save: false);
        other.Cell(1, 1).Formula("Rate+Total");
        other.Cell(2, 1).Formula("Data!B1*2");
        other.Cell(3, 1).Formula("'Data'!B1*3");
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        loaded["Data"].Name = "My data";
        loaded.AddSheet("Data");
        loaded["Other"].Cell(1, 1).Formula("Rate*2");
        // This one now means the new sheet, although its text is the loaded one.
        loaded["Other"].Cell(3, 1).Formula("'Data'!B1*3");
        Assert.True(loaded.RemoveNamedRange("Total"));

        using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.Null(saved.GetNamedRange("Total"));
        Assert.Equal("Rate*2", saved["Other"].GetFormulaText(1, 1));
        Assert.Equal("'My data'!B1*2", saved["Other"].GetFormulaText(2, 1));
        Assert.Equal("'Data'!B1*3", saved["Other"].GetFormulaText(3, 1));
    }

    [Fact]
    public void Deleting_local_names_does_not_retarget_validation_condition_or_unknown_future_formulas() {
        using var seed = ExcelDocument.Create();
        var first = seed.AddSheet("First"); first.Cell(1, 1).Value(10);
        var retained = seed.AddSheet("Retained"); retained.Cell(1, 1).Value(20);
        seed.SetNamedRange("RemovedLocal", "A1", first, save: false);
        seed.SetNamedRange("RetainedValue", "'Retained'!A1", save: false);
        byte[] original = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        var source = XlsbWorkbookReader.Load(original);
        uint nameId = checked((uint)source.DefinedNames.ToList().FindIndex(name => name.Name == "RetainedValue") + 1);
        byte[] expression = new byte[] { 0x43 }.Concat(BitConverter.GetBytes(nameId)).Concat(new byte[] { 0x1E, 0, 0, 0x0D }).ToArray();
        byte[] validation = Validation(expression);
        byte[] condition = Condition(expression);
        byte[] future = Future(expression);
        byte[] worksheet;
        using (var archive = new ZipArchive(new MemoryStream(original), ZipArchiveMode.Read)) {
            using var input = archive.GetEntry("xl/worksheets/sheet2.bin")!.Open(); var records = XlsbRecordReader.ReadAll(input);
            using var output = new MemoryStream();
            foreach (var record in records) {
                if (record.Type == 130) {
                    XlsbRecordWriter.Write(output, 64, validation);
                    XlsbRecordWriter.Write(output, 463, condition);
                    XlsbRecordWriter.Write(output, 464);
                    XlsbRecordWriter.Write(output, 35, new byte[4]);
                    XlsbRecordWriter.Write(output, 0x3FFE, future);
                    XlsbRecordWriter.Write(output, 36);
                }
                XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            worksheet = output.ToArray();
        }
        byte[] modified;
        using (var output = new MemoryStream()) {
            output.Write(original, 0, original.Length);
            using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
                archive.GetEntry("xl/worksheets/sheet2.bin")!.Delete();
                using var target = archive.CreateEntry("xl/worksheets/sheet2.bin").Open(); target.Write(worksheet, 0, worksheet.Length);
            }
            modified = output.ToArray();
        }
        using var document = ExcelDocument.Load(new MemoryStream(modified));
        document.RemoveSheet("First");
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        var loaded = XlsbWorkbookReader.Load(saved);
        Assert.Single(loaded.DefinedNames);
        using var result = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        using var resultPart = result.GetEntry("xl/worksheets/sheet2.bin")!.Open();
        var actual = XlsbRecordReader.ReadAll(resultPart);
        foreach (var item in new[] { (Type: 64, Start: 44), (Type: 463, Start: 50), (Type: 0x3FFE, Start: 20) }) {
            byte[] bytes = actual.Single(record => record.Type == item.Type).Data;
            byte[] tokens = bytes.Skip(item.Start).Take(expression.Length).ToArray();
            Assert.True(XlsbFormulaTextReader.TryRead(tokens, out string? text, loaded));
            Assert.Equal("RetainedValue>0", text);
        }
        Assert.Equal(new byte[] { 0xAB, 0xCD }, actual.Single(record => record.Type == 0x3FFE).Data.Skip(actual.Single(record => record.Type == 0x3FFE).Data.Length - 2));
    }

    private static void Write(Stream output, byte[] bytes) => output.Write(bytes, 0, bytes.Length);

    private static byte[] Parsed(byte[] tokens) => BitConverter.GetBytes(tokens.Length).Concat(tokens).Concat(new byte[4]).ToArray();
    private static byte[] Validation(byte[] tokens) {
        using var output = new MemoryStream();
        Write(output, BitConverter.GetBytes(7)); Write(output, BitConverter.GetBytes(1)); Write(output, new byte[16]);
        for (int index = 0; index < 4; index++) Write(output, BitConverter.GetBytes(uint.MaxValue));
        Write(output, Parsed(tokens)); Write(output, Parsed(Array.Empty<byte>())); return output.ToArray();
    }
    private static byte[] Condition(byte[] tokens) {
        using var output = new MemoryStream(); byte[] header = new byte[42];
        BitConverter.GetBytes(2).CopyTo(header, 0); BitConverter.GetBytes(1).CopyTo(header, 12); BitConverter.GetBytes(tokens.Length).CopyTo(header, 30);
        Write(output, header); Write(output, BitConverter.GetBytes(uint.MaxValue)); Write(output, Parsed(tokens)); return output.ToArray();
    }
    private static byte[] Future(byte[] tokens) {
        using var output = new MemoryStream();
        Write(output, BitConverter.GetBytes(4)); Write(output, BitConverter.GetBytes(1)); Write(output, BitConverter.GetBytes(2));
        Write(output, BitConverter.GetBytes(tokens.Length)); Write(output, new byte[4]); Write(output, tokens); Write(output, new byte[] { 0xAB, 0xCD });
        return output.ToArray();
    }
}
