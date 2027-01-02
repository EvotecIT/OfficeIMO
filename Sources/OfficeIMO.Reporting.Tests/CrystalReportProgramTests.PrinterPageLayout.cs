using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Json;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void UngroupedDefaultFormRequiresTheCompletePortraitA4Record() {
        var printer = new CrystalPrinterSettings(1, 9, "crPaperSizeDefault", HasCompatibleDeviceOptions: true, UsesDeviceFonts: false);
        byte[] setup = CompactPortraitPageSetup(2);
        setup[13] = 0;
        Assert.False(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(setup))));
        Assert.True(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(setup)), allowUngroupedDefaultForm: true));
        Assert.False((printer with { Orientation = 2 }).MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(setup)), allowUngroupedDefaultForm: true));
        setup[19] = 1;
        Assert.False(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(setup)), allowUngroupedDefaultForm: true));
    }

    [Fact]
    public void CrystalCalendarPrinterQualifiesOnlyTheObservedPortraitDefaultFormVariant() {
        var printer = new CrystalPrinterSettings(1, 9, "crPaperSizeDefault", HasCompatibleDeviceOptions: true, UsesDeviceFonts: false);
        byte[] normal = CompactPortraitPageSetup(2);
        var landscape = printer with { Orientation = 2, FormName = "A4" };
        Assert.True(landscape.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(normal))));
        Assert.False(landscape.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(normal.Take(101).ToArray()))));
        normal[13] = 0;
        normal[23] = 4;
        byte[] calendar = (byte[])normal.Clone();
        calendar[19] = 1;

        Assert.True(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(normal)), allowAlternateDefaultForm: true));
        Assert.True(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(calendar)), allowAlternateDefaultForm: true));
        Assert.False(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(calendar))));
        Assert.False((printer with { Orientation = 2 }).MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(calendar)), allowAlternateDefaultForm: true));
        calendar[21] = 1;
        Assert.False(printer.MatchesPageSetupTail(CrystalPageExtension.Read(new CrystalRecordReader(calendar)), allowAlternateDefaultForm: true));
    }

    [Fact]
    public void VersionFourteenPaperWithoutPrinterAllowsOnlyTheZeroExtensionWord() {
        ReportDocument Read(byte[] extension, bool duplicate = false) {
            var source = PrinterPageDefinition(1, 9, "", 11904, 16834, 100, 2, extension, 2, withoutPrinter: true);
            if (duplicate) source = [.. source, .. Record(0x018e, Dword(12240), Dword(15840), UnsetTextReferences(4), Word(1))];
            var limits = new LegacyImportLimits();
            var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
            var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
            return CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default);
        }
        using var rows = PrinterRows();
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var output = Read(Word(0)).Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(16834 / 20d, Assert.Single(output.Pages).Height);
        Assert.Contains("Paper options", Assert.Throws<ReportException>(() => Read(Word(1))).Message);
        Assert.Contains("paper rectangles", Assert.Throws<ReportException>(() => Read(Word(0), duplicate: true)).Message);
    }

    [Fact]
    public void StandaloneSheetChecksItsPageOptionsEvenWithoutAPrinterOrRectangleExtension() {
        static ReportDocument Check(byte[] options, bool duplicate = false, bool extraSheet = false, bool printable = false) {
            var report = PrinterPageDefinition(1, 9, "", 11904, 16834, 100, 2, [], 2, withoutPrinter: true,
                standardSetup: true, setupExtension: options, duplicateSetup: duplicate);
            if (extraSheet) report = [.. report, .. Record(0x018e, Dword(11904), Dword(16834), UnsetTextReferences(4), Word(1))];
            using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", DefinitionStream(report))
            ]));
            Assert.False(CrystalReport.ReadDefinition(source).IsComplete);
            source.Position = 0;
            var document = CrystalReport.Load(source);
            Assert.Equal(printable ? null : "CRYSTAL_PRINT_UNSUPPORTED", document.PrintDiagnostic?.Code);
            Assert.Empty(document.Compile(ReportOutputs.ExcelData).Diagnostics);
            return document;
        }

        byte[] unknown = CompactPortraitPageSetup(2);
        unknown[83] = 90;
        // The stored sheet and margins still define the page. The unknown option is reported.
        Assert.Contains(Check(unknown, printable: true).Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report).Diagnostics,
            item => item.Code == "CRYSTAL_PRINT_PAGE_SETUP");
        Check([], duplicate: true);
        Check([], extraSheet: true);
    }

    [Fact]
    public void StandaloneSheetAcceptsAPaddedRectangleAndRefusesUnknownRectangleOptions() {
        ReportDocument Read(int width, byte[] extension, byte[] setup) {
            var source = PrinterPageDefinition(1, 9, "", width, 16841, 100, 2, extension, 2, withoutPrinter: true,
                setupExtension: setup, standardSetup: true);
            var limits = new LegacyImportLimits();
            var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
            var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
            return CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default);
        }
        byte[] setup = CompactPortraitPageSetup(2);
        using var rows = PrinterRows();
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var output = Read(11899, Dword(0), setup).Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal((594.95d, 842.05d), (Assert.Single(output.Pages).Width, output.Pages[0].Height));
        Assert.Equal(612d, Assert.Single(Read(12240, Dword(0), setup).Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report).Prepare(options).Run().Pages).Width);
        Assert.Contains("Paper options", Assert.Throws<ReportException>(() => Read(11899, Dword(1), setup)).Message);
    }

    [Theory]
    [InlineData(1, 9, "", 11904, 16836, 4)]
    [InlineData(1, 9, "", 11904, 16836, 4, true)]
    [InlineData(2, 1, "Letter", 15840, 12240, 0)]
    [InlineData(2, 10, "", 16834, 11904, 0)]
    public void CrystalPrinterLayoutKeepsTheVerifiedPaperRectangleAndMargins(
        int orientation, int paperSize, string formName, int width, int height, int extensionLength, bool named = false) {
        var definition = ReadPrinterPageLayout(orientation, paperSize, formName, width, height,
            paperExtension: new byte[extensionLength], named: named);
        using var rows = PrinterRows();
        var options = new ReportData { Tables = { ["Records"] = rows } };
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(width / 20d, page.Width);
        Assert.Equal(height / 20d, page.Height);
        var text = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal("First row", text.Value);
        Assert.Equal(12, text.Rectangle.Left); // Unspecified left margin uses the caller's 240 twips.
        Assert.Equal(18, text.Rectangle.Top); // The report's explicit 360-twip top margin wins.
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    public void CrystalCompactA4PageSetupKeepsAuthoredGeometryWithAndWithoutZeroPadding(int trailingBytes) {
        byte[] source = PrinterPageDefinition(1, 9, "", 11899, 16841, 100, 2, [], 2,
            setupExtension: CompactPortraitPageSetup(trailingBytes));
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
        var definition = CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default);
        using var rows = PrinterRows();
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData);
        var result = plan.Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var page = Assert.Single(result.Pages);
        Assert.Equal(11899 / 20d, page.Width);
        Assert.Equal(16841 / 20d, page.Height);
        var text = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal("First row", text.Value);
        Assert.Equal(new ReportRectangle(12, 18, 110, 12.5), text.Rectangle);
        Assert.Equal("First row", Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Label"]);
    }

    [Theory]
    [InlineData(12, 1, 9, 0, 90)]
    [InlineData(14, 1, 9, 2, 14)]
    [InlineData(14, 2, 9, 2, 88)]
    [InlineData(14, 2, 10, 2, 48)]
    public void NonDefaultCompactPrinterFieldRequiresLossAcceptanceForPresentationOnly(
        int version, int orientation, int paper, int padding, byte option) {
        var tail = CompactPortraitPageSetup(padding);
        tail[83] = option;
        var (width, height) = orientation == 1 ? (11904, 16834) : (16834, 11904);
        ReportDocument Read() {
            byte[] data = [.. Record(0x0064, Word(version), Word(0), [0, 0, 0]),
                .. PrinterPageDefinition(orientation, paper, "", width, height, 100, 2, [], 2,
                    setupExtension: tail, standardSetup: true)];
            var limits = new LegacyImportLimits();
            var fields = CrystalDatabaseField.ReadPushedFields(data, limits, default);
            var program = CrystalReportProgram.Read(data, fields, 0, limits, default);
            return CrystalLayoutReader.Read(data, fields, program, null!, 240, limits, default);
        }
        var report = Read();
        const string code = "CRYSTAL_PRINT_PRINTER_OPTION";
        Assert.Equal(code, Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf)).Code);
        Assert.Empty(report.Compile(ReportOutputs.ExcelData).Diagnostics);
        using var rows = PrinterRows();
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var plan = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Report);
        var result = plan.Prepare(options).Run();
        var loss = Assert.Single(result.LossesFor(ReportOutputs.Pdf));
        Assert.Equal(code, loss.Code);
        Assert.Equal(OfficeConversionLossKind.Unassessed, loss.LossKind);
        Assert.Empty(result.LossesFor(ReportOutputs.ExcelData));
        var page = Assert.Single(result.Pages);
        Assert.Equal((width / 20d, height / 20d), (page.Width, page.Height));
        Assert.Equal("First row", Assert.Single(page.Items.OfType<PlacedReportText>()).Value);
        using var rdl = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Fail));
        Assert.Contains(blocked.Report.Diagnostics, item => item.Code == code);
        Assert.Empty(rdl.ToArray());
        var allowed = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(allowed.Diagnostics, item => item.Code == code);
        tail[82] = 1;
        Assert.Contains("Printer page setup options", Assert.Throws<ReportException>(() => Read()).Message);
    }

    [Theory]
    [InlineData(19, 2)]
    [InlineData(79, 1)]
    [InlineData(83, 90)]
    [InlineData(102, 1)]
    public void CrystalCompactA4PageSetupRejectsAlteredOptionBytes(int position, byte value) {
        byte[] extension = CompactPortraitPageSetup(2);
        extension[position] = value;
        byte[] source = PrinterPageDefinition(1, 9, "", 11899, 16841, 100, 2, [], 2, setupExtension: extension);
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
        var error = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Printer page setup options", error.Message);
    }

    [Theory]
    [InlineData(1, 15840, 12240, 0, 1)]
    [InlineData(10, 16834, 11904, 2, 0)]
    public void CompactLandscapePrinterRetainsTheDeviceRectangle(int paper, int width, int height, int padding, byte option) {
        byte[] extension = CompactPortraitPageSetup(padding);
        extension[79] = option;
        var definition = ReadPrinterPageLayout(2, paper, "", width, height, setupExtension: extension);
        using var rows = PrinterRows();
        var options = new ReportData { Tables = { ["Records"] = rows } };
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal((width / 20d, height / 20d), (page.Width, page.Height));
        extension[79] ^= 1;
        var error = Assert.Throws<ReportException>(() => ReadPrinterPageLayout(2, paper, "", width, height, setupExtension: extension));
        Assert.Contains("Printer page setup options", error.Message);
    }

    [Fact]
    public void CrystalNamedLandscapeA4PageSetupKeepsAuthoredGeometry() {
        const string formName = "A4 (210x297mm)";
        var extension = CompactPortraitPageSetup(2);
        extension[79] = 1;
        var definition = ReadPrinterPageLayout(2, 9, formName, 16840, 11907, setupExtension: extension);
        using var rows = PrinterRows();
        var run = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var page = Assert.Single(run.Pages);
        Assert.Equal(842, page.Width);
        Assert.Equal(595.35, page.Height);
        var text = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal("First row", text.Value);
        Assert.Equal(new ReportRectangle(12, 18, 110, 12.5), text.Rectangle);
    }

    [Theory]
    [InlineData("", 2, 1)]
    [InlineData("A4", 2, 1)]
    [InlineData("A4 (210x297mm)", 0, 1)]
    [InlineData("A4 (210x297mm)", 2, 2)]
    public void CrystalNamedLandscapeA4PageSetupRejectsUnqualifiedVariants(string formName, int trailingBytes, byte option) {
        var extension = CompactPortraitPageSetup(trailingBytes);
        extension[79] = option;
        var error = Assert.Throws<ReportException>(() => ReadPrinterPageLayout(2, 9, formName, 16840, 11907,
            setupExtension: extension));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Printer page setup options", error.Message);
    }

    private static byte[] CompactPortraitPageSetup(int trailingBytes) => [
        0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
        0, 1, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0,
        0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1,
        0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 1, 0, 0, 0,
        0, 0, 249, 101, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
        0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0,
        1, 0, 1, 0, 0, .. new byte[trailingBytes]
    ];

    [Theory]
    [InlineData(2, 9, "", 11904, 16836, 100, 2, false, "Device-specific printer layout")]
    [InlineData(2, 10, "", 15840, 12240, 100, 2, false, "Device-specific printer layout")]
    [InlineData(2, 10, "", 11904, 16834, 100, 2, false, "Device-specific printer layout")]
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
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        var plan = definition.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report);
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", Assert.Single(plan.Diagnostics).Code);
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
        var inspected = CrystalReport.InspectReport(file, null, 240);
        Assert.Null(inspected.DataDiagnostic);
        Assert.Equal(code, inspected.PrintDiagnostic?.Code);

        file.Position = 0;
        var (definition, _) = CrystalReport.LoadReport(file, [], false, 240);
        var blocked = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(code, blocked.Code);
        Assert.Contains(reason, blocked.Message);
        using var rows = PrinterRows();
        var options = new ReportData { Tables = { ["Records"] = rows } };
        var output = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal("First row", Assert.Single(Assert.Single(output.Tables).Rows.Cast<DataRow>())["Items.Label"]);
    }

    [Fact]
    public void CrystalReportWithAnUnsupportedSavedCatalogCanRunWithApplicationRows() {
        byte[] source = PrinterPageDefinition(1, 9, "", 11904, 16836, 100, 2, [], 2);
        byte[] descriptor = SavedRecord(0x0040, 0x0701, Reference("Items.Label", 0, 0), Word(0xffff));
        byte[] field = SavedRecord(0x0007, 0x0701, SavedRecord(0x0041, 0x0701, descriptor, Word(0), Word(1)));
        using var file = new MemoryStream(Container([.. field, .. DirectoryRecord(24)]));
        var (definition, saved) = CrystalReport.LoadReport(file, [], false, 240);
        Assert.Null(saved);
        using var rows = PrinterRows();
        rows.Rows.Add("Second row");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        var table = Assert.Single(result.Tables);
        Assert.Equal(typeof(string), table.Columns["Items.Label"]!.DataType);
        Assert.Equal(new[] { "First row", "Second row" }, table.Rows.Cast<DataRow>().Select(row => row["Items.Label"]));

        file.Position = 0;
        var unsupported = Assert.Throws<NotSupportedException>(() => CrystalReport.LoadReport(file, [], true, 240));
        Assert.Contains("non-inline database field", unsupported.Message);

        file.Position = 0;
        var inspection = CrystalReport.Format.Inspect(file, default);
        var entry = new ReportInventoryEntry("portrait.rpt", "Crystal Reports", null, inspection);
        Assert.Null(entry.Finding);
        Assert.Null(entry.DeclaredSavedRows);
        Assert.Equal(ReportInventoryStatus.Supported, entry.Readiness[ReportOutputs.ExcelData].Status);
        Assert.Equal(ReportInventoryStatus.Blocked, entry.SavedDataFinding?.Status);
        Assert.Equal("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", entry.SavedDataFinding?.Code);
        var inventory = new ReportInventory([entry]);
        Assert.Equal(1, inventory.BlockerTotals["CRYSTAL_SAVED_CATALOG_UNSUPPORTED"]);
        string inventoryPath = Path.GetTempFileName();
        try {
            inventory.SaveAsJson(inventoryPath);
            var json = JsonData.Parse(File.ReadAllText(inventoryPath));
            Assert.True(json.TryGetProperty("reports", out var reports));
            Assert.True(Assert.Single(reports.Items).TryGetProperty("savedDataFinding", out var savedFinding));
            Assert.True(savedFinding.TryGetProperty("code", out var code));
            Assert.Equal("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", code.GetString());
            inventory.SaveAsHtml(inventoryPath);
            Assert.Contains("Saved data Blocked (CRYSTAL_SAVED_CATALOG_UNSUPPORTED)", File.ReadAllText(inventoryPath));
        } finally {
            File.Delete(inventoryPath);
        }

        byte[] end = SavedRecord(2, 0x0701);
        byte[] start = SavedRecord(1, 0x0701, Word(1), Word(0));
        byte[] empty = [.. Word(4), .. new byte[8], 0, 1, 0, 0, 0, 1, 0, 1, .. new byte[4],
            .. Enumerable.Repeat(new byte[] { 0, 0, 0, 0, 9, 0 }, 4).SelectMany(part => part),
            .. new byte[54], 8, .. new byte[13], 8, .. new byte[9]];
        byte[] directory = SavedRecord(0x002d, 0x0701, empty);
        CheckEmptyManager([.. SavedRecord(1, 0x0701, new byte[4]), .. end]);
        CheckEmptyManager([.. start, .. directory, .. end]);
        RejectMalformedCatalog([.. start, .. directory], "no directory");
        RejectMalformedCatalog([.. start, .. directory, .. SavedRecord(0x006d, 0x0800, Dword(1)), .. end], "no directory");
        RejectMalformedCatalog([.. start, .. SavedRecord(0x0003, 0x0702, new byte[6]), .. directory, .. end], "no directory");
        empty[52] = 1;
        RejectMalformedCatalog([.. start, .. SavedRecord(0x002d, 0x0701, empty), .. end], "no directory");
        RejectMalformedCatalog(field, "no directory");
        RejectMalformedCatalog([.. field, .. DirectoryRecord(0)], "invalid batch bounds");

        void CheckEmptyManager(byte[] catalog) {
            using var input = new MemoryStream(Container(catalog));
            var (report, records) = CrystalReport.LoadReport(input, [], false, 240);
            Assert.Null(records);
            var output = report.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
            Assert.Equal("Second row", Assert.Single(output.Tables).Rows[1]["Items.Label"]);
            input.Position = 0;
            var missing = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(input, [], true, 240));
            Assert.Equal("CRYSTAL_SAVED_DATA_MISSING", missing.Code);
        }

        void RejectMalformedCatalog(byte[] catalog, string reason) {
            using var invalid = new MemoryStream(Container(catalog));
            var malformed = Assert.Throws<InvalidDataException>(() => CrystalReport.LoadReport(invalid, [], false, 240));
            Assert.Contains(reason, malformed.Message);
            invalid.Position = 0;
            Assert.Throws<InvalidDataException>(() => CrystalReport.Format.Inspect(invalid, default));
        }

        static byte[] DirectoryRecord(int length) {
            byte[] batch = SavedRecord(0x006d, 0x0800, Dword(1), Dword(9), Dword(0), Dword(length), Word(3),
                Dword(9), Dword(0), Dword(9));
            return SavedRecord(0x002d, 0x0701, Word(9), new byte[4], Dword(1), new byte[12], Dword(3),
                new byte[26], Dword(24), new byte[32], Word(1), new byte[6], batch);
        }

        byte[] Container(byte[] catalog) => OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(0, source)),
            new OfficeCompoundStream("DataSourceManager 0l", DefinitionStream(1, catalog)),
            new OfficeCompoundStream("ReportInfo", [0])
        ]);

        static byte[] DefinitionStream(byte minorSchema, byte[] payload) =>
            [0xa4, 0, 0xff, 0xff, 7, minorSchema, 0, 6, 0, 0, 1, 0, 0, 0, .. OfficeZlibCodec.Compress(payload)];

        static byte[] SavedRecord(ushort tag, ushort schema, params byte[][] payload) {
            byte[] record = Record(tag, payload);
            record[2] = (byte)(schema >> 8);
            record[3] = (byte)schema;
            return record;
        }
    }

    private static DataTable PrinterRows() {
        var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add("First row");
        return rows;
    }

    private static ReportDocument ReadPrinterPageLayout(
        int orientation, int paperSize, string formName, int width, int height, int scale = 100, int color = 2,
        byte[]? paperExtension = null, int fontOption = 2, bool portableFonts = false, byte[]? setupExtension = null, bool named = false) {
        byte[] source = PrinterPageDefinition(orientation, paperSize, formName, width, height, scale, color,
            paperExtension ?? [], fontOption, setupExtension: setupExtension, named: named);
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
        return CrystalLayoutReader.Read(source, fields, program, null!, 240, limits, default, portableFonts);
    }

    private static byte[] PrinterPageDefinition(int orientation, int paperSize, string formName, int width, int height,
        int scale, int color, byte[] paperExtension, int fontOption, bool shortPaperRecord = false,
        bool duplicateSetup = false, byte[]? setupExtension = null, bool growLabel = false, int labelWidth = 2200,
        byte[]? growthExtension = null, int labelHeight = 250, bool named = false, bool withoutPrinter = false, bool standardSetup = false) {
        var fieldRef = Reference("Items.Label", 0, 0);
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] SectionFormat() => Record(0x00ff,
            Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), UnsetTextReferences(14));
        byte[] field = [
            .. Record(0x009f, NativeTextGeometry(labelWidth, labelHeight), fieldRef, new byte[6], Word(0), [0]),
            .. NativeTextProperties(true, unset, left: 0, top: 0, grows: growLabel, growthExtension: growthExtension), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] printer = [
            .. (named ? Record(0x0003, Word(1), Name("winspool"), Name("Test Printer"), Name("LPT1:")) : Record(0x0005, Word(1))),
            .. Record(0x0007, Dword(formName.Length == 0 ? 0xff13 : 0x1ff13), Word(orientation), Word(paperSize),
                Word(scale), Word(1), Word(15), Word(600), Word(color), Word(1), Word(600), Word(fontOption), Word(1),
                formName.Length == 0 ? [] : Name(formName)),
            .. Record(named ? (ushort)0x0004 : (ushort)0x0006)
        ];
        byte[] setup = Record(0x0066, [0, standardSetup ? (byte)0 : (byte)4, 0], Dword(int.MinValue), Dword(int.MinValue),
            Dword(standardSetup ? int.MinValue : 360), Dword(int.MinValue),
            setupExtension ?? []);
        return [
            .. withoutPrinter ? Record(0x0064, Word(14), new byte[3]) : [],
            .. Record(0x016d, new byte[32]),
            .. Field("Label", CrystalSavedFieldType.String),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. setup, .. (duplicateSetup ? setup : []), .. withoutPrinter ? [] : printer,
            .. (shortPaperRecord ? Record(0x018e, Dword(width)) :
                Record(0x018e, Dword(width), Dword(height), UnsetTextReferences(4), Word(1), paperExtension)),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x0095, Record(0x008c, Dword(Math.Max(500, labelHeight)), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(),
            .. field, .. Record(0x0096), .. Record(0x008b),
            .. Record(0x008a, Dword(0), Word(0)), .. Record(0x009c), .. SectionFormat(), .. Record(0x008b), .. Record(0x0087)
        ];
    }
}
