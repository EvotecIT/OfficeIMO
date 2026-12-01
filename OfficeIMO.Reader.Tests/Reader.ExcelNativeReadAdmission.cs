using System.Data.Common;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.Archives;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderExcelNativeReadAdmissionTests {
    [Theory]
    [InlineData("MaxSharedStringItems", 1)]
    [InlineData("MaxSharedStringItemCharacters", 1)]
    [InlineData("MaxSharedStringCharacters", 6)]
    [InlineData("MaxMetadataPartBytes", 64)]
    [InlineData("MaxWorksheets", 1)]
    [InlineData("MaxInputBytes", 64)]
    public void NativeDataReaderPreservesConfiguredAdmission(string name, long maximum) {
        byte[] bytes = Workbook();
        ExcelReaderOptions options = Configure(name, maximum);
        OfficeInspectionResourceLimitException error = Assert.Throws<OfficeInspectionResourceLimitException>(() => {
            using DbDataReader reader = ExcelDocument.OpenReader(new MemoryStream(bytes, writable: false), options);
            do { while (reader.Read()) _ = reader.GetValue(0); } while (reader.NextResult());
        });
        Assert.Equal("excel", error.Owner); Assert.Equal(name, error.LimitName); Assert.Equal(maximum, error.Maximum);
    }

    [Theory]
    [InlineData("MaxSharedStringItems", 1, "loaded")]
    [InlineData("MaxSharedStringItems", 1, "loaded-editable")]
    [InlineData("MaxSharedStringItemCharacters", 1, "loaded")]
    [InlineData("MaxSharedStringCharacters", 6, "loaded")]
    [InlineData("MaxSharedStringItems", 1, "direct")]
    [InlineData("MaxSharedStringItems", 1, "incremental")]
    [InlineData("MaxSharedStringItems", 1, "batch")]
    [InlineData("MaxSharedStringItems", 1, "folder")]
    [InlineData("MaxSharedStringItems", 1, "zip")]
    public async Task ReaderProjectionKeepsNativeAdmissionTerminal(string name, long maximum, string route) {
        byte[] bytes = Workbook();
        var format = new ReaderExcelOptions { HeadersInFirstRow = false, ReadOptions = Configure(name, maximum) };
        var options = new ReaderOptions { Projection = route == "zip" ? ReaderProjection.Full : ReaderProjection.TextAndMetadata };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler(format).AddArchiveHandler().Build();
        string directory = Path.Combine(Path.GetTempPath(), "excel-admission-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
        try {
            ReaderResourceLimitException error = await Assert.ThrowsAsync<ReaderResourceLimitException>(async () => {
                if (route == "loaded" || route == "loaded-editable") {
                    using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes), new ExcelLoadOptions { AccessMode = route == "loaded" ? DocumentAccessMode.ReadOnly : DocumentAccessMode.ReadWrite });
                    document.ReadDocument("source.xlsx", options, format);
                } else if (route == "direct") reader.ReadDocument(bytes, "source.xlsx", options);
                else if (route == "zip") reader.ReadDocument(Wrap(bytes), "source.zip", options);
                else {
                    string path = Path.Combine(directory, "source.xlsx"); File.WriteAllBytes(path, bytes);
                    if (route == "incremental") reader.Enumerate(path, options).ToArray();
                    else if (route == "batch") await reader.ReadDocumentsDetailedAsync(new[] { path }, options);
                    else reader.EnumerateFolder(directory, options: options).ToArray();
                }
            });
            Assert.Equal("excel." + name, error.LimitName); Assert.Equal(maximum, error.Maximum);
            OfficeInspectionResourceLimitException native = Assert.IsType<OfficeInspectionResourceLimitException>(error.InnerException);
            Assert.Equal(name, native.LimitName); Assert.Equal(maximum, native.Maximum);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public async Task MalformedWorkbookRemainsAnOrdinaryPerFileFailure() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            File.WriteAllBytes(path, new byte[] { 1, 2, 3 });
            ReaderDocumentReadOutcome outcome = Assert.Single(await new OfficeDocumentReaderBuilder().AddExcelHandler().Build().ReadDocumentsDetailedAsync(new[] { path }));
            Assert.NotNull(outcome.Error); Assert.IsNotType<ReaderResourceLimitException>(outcome.Error); Assert.Null(outcome.Document);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Fact]
    public void OrdinaryLoadedProjectionRetainsCallerAndFullOutput() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(Workbook()));
        OfficeDocumentReadResult result = document.ReadDocument("source.xlsx", formatOptions: new ReaderExcelOptions { HeadersInFirstRow = false });
        Assert.Contains(result.Chunks, chunk => chunk.Text!.Contains("first", StringComparison.Ordinal));
        Assert.NotNull(document.OpenXmlDocument.WorkbookPart); Assert.Equal(2, document.Sheets.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NativeInputBudgetRestoresCallerStream(bool asynchronous) {
        using var stream = new MemoryStream(Workbook(), writable: false);
        stream.Position = 7;
        var options = new ExcelReaderOptions { MaxInputBytes = 64 };
        OfficeInspectionResourceLimitException error = asynchronous
            ? await Assert.ThrowsAsync<OfficeInspectionResourceLimitException>(async () => { using var reader = await ExcelDocument.OpenReaderAsync(stream, options); _ = reader.FieldCount; })
            : Assert.Throws<OfficeInspectionResourceLimitException>(() => { using var reader = ExcelDocument.OpenReader(stream, options); _ = reader.FieldCount; });
        Assert.Equal("excel", error.Owner); Assert.Equal(nameof(ExcelReaderOptions.MaxInputBytes), error.LimitName); Assert.Equal(64, error.Maximum);
        Assert.Equal(7, stream.Position); Assert.True(stream.CanRead);
    }

    [Theory]
    [InlineData("MaxMetadataPartBytes", 64)]
    [InlineData("MaxWorksheets", 1)]
    public void NativeSdkMetadataAndNameOnlyRoutesKeepExactLimit(string name, long maximum) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsm");
        try {
            File.WriteAllBytes(path, Workbook());
            OfficeInspectionResourceLimitException error = Assert.Throws<OfficeInspectionResourceLimitException>(() => { using var reader = ExcelDocument.OpenReader(path, Configure(name, maximum)); _ = reader.FieldCount; });
            Assert.Equal("excel", error.Owner); Assert.Equal(name, error.LimitName); Assert.Equal(maximum, error.Maximum);
        } finally { File.Delete(path); }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeDataReaderConfiguredAllocationBoundsRemainTyped(bool columns) {
        var options = new ExcelReaderOptions { HasHeaderRow = false, A1Range = "A1:B2", MaxDataReaderChunkRows = 1 };
        if (columns) options.MaxDataReaderColumns = 1;
        else options.MaxDataReaderBufferedCells = 1;
        OfficeInspectionResourceLimitException error = Assert.Throws<OfficeInspectionResourceLimitException>(() => { using var reader = ExcelDocument.OpenReader(new MemoryStream(Workbook(), writable: false), options); _ = reader.FieldCount; });
        Assert.Equal("excel", error.Owner);
        Assert.Equal(columns ? nameof(ExcelReaderOptions.MaxDataReaderColumns) : nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), error.LimitName);
        Assert.Equal(1, error.Maximum);
    }

    [Fact]
    public void LoadedProjectionDoesNotRetroactivelyAdmitPackageInput() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(Workbook()));
        var format = new ReaderExcelOptions { HeadersInFirstRow = false, ReadOptions = new ExcelReaderOptions { MaxInputBytes = 1, MaxMetadataPartBytes = 1, MaxWorksheets = 1 } };
        OfficeDocumentReadResult result = document.ReadDocument("source.xlsx", new ReaderOptions { Projection = ReaderProjection.TextAndMetadata }, format);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("first", StringComparison.Ordinal));
        Assert.Equal(2, document.Sheets.Count);
    }

    [Fact]
    public void NativeProjectionFailurePreservesLoadedOwnerAndReadScope() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(Workbook()));
        Assert.Throws<ReaderResourceLimitException>(() => document.ReadDocument("source.xlsx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata },
            new ReaderExcelOptions { HeadersInFirstRow = false, ReadOptions = Configure(nameof(ExcelReaderOptions.MaxSharedStringItems), 1) }));
        Assert.Equal(2, document.Sheets.Count); Assert.NotNull(document.OpenXmlDocument.WorkbookPart);
        OfficeDocumentReadResult recovered = document.ReadDocument("source.xlsx", formatOptions: new ReaderExcelOptions { HeadersInFirstRow = false });
        Assert.Contains(recovered.Chunks, chunk => chunk.Text.Contains("second", StringComparison.Ordinal));
    }

    private static ExcelReaderOptions Configure(string name, long maximum) {
        var options = new ExcelReaderOptions { HasHeaderRow = false };
        switch (name) {
            case "MaxSharedStringItems": options.MaxSharedStringItems = (int)maximum; break;
            case "MaxSharedStringItemCharacters": options.MaxSharedStringItemCharacters = (int)maximum; break;
            case "MaxSharedStringCharacters": options.MaxSharedStringCharacters = maximum; break;
            case "MaxMetadataPartBytes": options.MaxMetadataPartBytes = (int)maximum; break;
            case "MaxWorksheets": options.MaxWorksheets = (int)maximum; break;
            case "MaxInputBytes": options.MaxInputBytes = maximum; break;
        }
        return options;
    }

    private static byte[] Workbook() {
        using var package = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Evidence");
            sheet.Cell(1, 1).SetValue("first");
            sheet.Cell(2, 1).SetValue("second");
            document.AddSheet("Second");
            document.Save(package);
        }
        package.Position = 0;
        using (SpreadsheetDocument authored = SpreadsheetDocument.Open(package, true)) {
            WorkbookPart workbook = authored.WorkbookPart!;
            SharedStringTablePart strings = workbook.SharedStringTablePart ?? workbook.AddNewPart<SharedStringTablePart>();
            strings.SharedStringTable = new SharedStringTable(new SharedStringItem(new Text("first")), new SharedStringItem(new Text("second"))) { Count = 2, UniqueCount = 2 };
            Worksheet worksheet = workbook.WorksheetParts.First().Worksheet;
            Cell[] cells = worksheet.Descendants<Cell>().ToArray();
            for (int index = 0; index < cells.Length; index++) {
                cells[index].DataType = CellValues.SharedString;
                cells[index].CellValue = new CellValue(index.ToString());
                cells[index].InlineString = null;
            }
            worksheet.Save();
        }
        return package.ToArray();
    }

    private static byte[] Wrap(byte[] bytes) {
        using var output = new MemoryStream();
        using (var archive = new System.IO.Compression.ZipArchive(output, System.IO.Compression.ZipArchiveMode.Create, true)) {
            using Stream member = archive.CreateEntry("source.xlsx").Open(); member.Write(bytes, 0, bytes.Length);
        }
        return output.ToArray();
    }
}
