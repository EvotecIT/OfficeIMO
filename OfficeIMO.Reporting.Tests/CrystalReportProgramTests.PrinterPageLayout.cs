using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(1, 9, "", 11904, 16836, 4)]
    [InlineData(2, 1, "Letter", 15840, 12240, 0)]
    public void CrystalPrinterLayoutKeepsTheVerifiedPaperRectangleAndMargins(
        int orientation, int paperSize, string formName, int width, int height, int extensionLength) {
        var definition = ReadPrinterPageLayout(orientation, paperSize, formName, width, height,
            paperExtension: new byte[extensionLength]);
        using var rows = PrinterRows();
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(width / 20d, page.Width);
        Assert.Equal(height / 20d, page.Height);
        var text = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal("First row", text.Value);
        Assert.Equal(12, text.Rectangle.Left); // Unspecified left margin uses the caller's 240 twips.
        Assert.Equal(18, text.Rectangle.Top); // The report's explicit 360-twip top margin wins.
    }

    [Theory]
    [InlineData(2, 9, "", 11904, 16836, 100, 2, false, "Device-specific printer layout")]
    [InlineData(1, 1, "", 11904, 16836, 100, 2, false, "Device-specific printer layout")]
    [InlineData(1, 9, "Letter", 11904, 16836, 100, 2, false, "Device-specific printer layout")]
    [InlineData(1, 9, "", 11904, 16836, 90, 2, false, "Device-specific printer layout")]
    [InlineData(1, 9, "", 11904, 16836, 100, 1, false, "Device-specific printer layout")]
    [InlineData(1, 9, "", 11904, 16836, 100, 2, true, "Paper options")]
    public void CrystalPrinterLayoutRejectsUnqualifiedPrintOptionsWithAValidDataProgram(
        int orientation, int paperSize, string formName, int width, int height, int scale, int color, bool extraOption, string reason) {
        var error = Assert.Throws<ReportException>(() => ReadPrinterPageLayout(orientation, paperSize, formName,
            width, height, scale, color, extraOption ? [0, 1] : []));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    [Fact]
    public void CrystalPrinterDeviceFontsRequireThePortableFontChoice() {
        var error = Assert.Throws<ReportException>(() => ReadPrinterPageLayout(1, 9, "", 11904, 16836, fontOption: 3));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Printer device font substitution", error.Message);
        var definition = ReadPrinterPageLayout(1, 9, "", 11904, 16836, fontOption: 3, portableFonts: true);
        Assert.Null(definition.PrintDiagnostic);
    }

    [Theory]
    [InlineData(true, false, "CRYSTAL_PRINT_INVALID", "record field exceeds")]
    [InlineData(false, true, "CRYSTAL_PRINT_UNSUPPORTED", "Multiple or missing printer page setups")]
    [InlineData(false, false, "CRYSTAL_PRINT_UNSUPPORTED", "Printer page setup options")]
    public void CrystalPrinterLayoutFailuresPreserveTabularExecution(bool shortPaperRecord, bool duplicateSetup, string code, string reason) {
        byte[] source = PrinterPageDefinition(1, 9, "", 11904, 16836, scale: 100, color: 2, paperExtension: [],
            fontOption: 2, shortPaperRecord, duplicateSetup, setupExtension: shortPaperRecord || duplicateSetup ? [] : [0, 1]);
        byte[] contents = [0xa4, 0, 0xff, 0xff, 7, 0, 0, 6, 0, 0, 1, 0, 0, 0, .. OfficeZlibCodec.Compress(source)];
        byte[] container = OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", contents)]);
        using var file = new MemoryStream(container);
        var inspected = CrystalReportImport.InspectReport(file, null, 240);
        Assert.Null(inspected.DataDiagnostic);
        Assert.Equal(code, inspected.PrintDiagnostic?.Code);

        file.Position = 0;
        var (definition, _) = CrystalReportImport.LoadReport(file, [], false, 240);
        var blocked = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(code, blocked.Code);
        Assert.Contains(reason, blocked.Message);
        using var rows = PrinterRows();
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        var output = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal("First row", Assert.Single(Assert.Single(output.Tables).Rows.Cast<DataRow>())["Items.Label"]);
    }

    private static DataTable PrinterRows() {
        var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add("First row");
        return rows;
    }

    private static ReportDefinition ReadPrinterPageLayout(
        int orientation, int paperSize, string formName, int width, int height, int scale = 100, int color = 2,
        byte[]? paperExtension = null, int fontOption = 2, bool portableFonts = false) {
        byte[] source = PrinterPageDefinition(orientation, paperSize, formName, width, height, scale, color,
            paperExtension ?? [], fontOption);
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
        return CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default, portableFonts);
    }

    private static byte[] PrinterPageDefinition(int orientation, int paperSize, string formName, int width, int height,
        int scale, int color, byte[] paperExtension, int fontOption, bool shortPaperRecord = false,
        bool duplicateSetup = false, byte[]? setupExtension = null) {
        var fieldRef = Reference("Items.Label", 0, 0);
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] SectionFormat() => Record(0x00ff,
            Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), UnsetTextReferences(14));
        byte[] field = [
            .. Record(0x009f, NativeTextGeometry(2200, 250), fieldRef, new byte[6], Word(0), [0]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] printer = [
            .. Record(0x0005, Word(1)),
            .. Record(0x0007, Dword(formName.Length == 0 ? 0xff13 : 0x1ff13), Word(orientation), Word(paperSize),
                Word(scale), Word(1), Word(15), Word(600), Word(color), Word(1), Word(600), Word(fontOption), Word(1),
                formName.Length == 0 ? [] : Name(formName)),
            .. Record(0x0006)
        ];
        byte[] setup = Record(0x0066, [0, 4, 0], Dword(int.MinValue), Dword(int.MinValue), Dword(360), Dword(int.MinValue),
            setupExtension ?? []);
        return [
            .. Record(0x016d, new byte[32]),
            .. Field("Label", CrystalSavedFieldType.String),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. setup, .. (duplicateSetup ? setup : []), .. printer,
            .. (shortPaperRecord ? Record(0x018e, Dword(width)) :
                Record(0x018e, Dword(width), Dword(height), UnsetTextReferences(4), Word(1), paperExtension)),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x0095, Record(0x008c, Dword(500), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(),
            .. field, .. Record(0x0096), .. Record(0x008b),
            .. Record(0x008a, Dword(0), Word(0)), .. Record(0x009c), .. SectionFormat(), .. Record(0x008b), .. Record(0x0087)
        ];
    }
}
