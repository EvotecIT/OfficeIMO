using System.Data.Common;
using System.Text;
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// DataConversion.Convert with workbook providers: XLSX, XLSB and XLS from the Excel provider, ODS from Excel.OpenDocument.
public class WorkbookConversionTests {
    private static DataConversionOptions WithProviders(DataConversionOptions? options = null) {
        options ??= new DataConversionOptions();
        options.Formats.Add(ExcelDataFormats.Provider);
        options.Formats.Add(OdsDataFormats.Provider);
        return options;
    }

    private static byte[] Run(byte[] input, DataFormat source, DataFormat target, DataConversionOptions? options = null) {
        using var output = new MemoryStream();
        DataConversion.Convert(new MemoryStream(input), source, output, target, WithProviders(options));
        return output.ToArray();
    }

    private static byte[] Text(string value) => Encoding.UTF8.GetBytes(value);

    private static string Text(byte[] value) => Encoding.UTF8.GetString(value);

    [Theory]
    [InlineData(DataFormat.Xlsx)]
    [InlineData(DataFormat.Xlsb)]
    [InlineData(DataFormat.Xls)]
    [InlineData(DataFormat.Ods)]
    public void CsvRoundTripsThroughEachWorkbookFormat(DataFormat workbook) {
        byte[] book = Run(Text("Name,Qty\r\nAlpha,1\r\n\"Beta, Inc\",2\r\n"), DataFormat.Csv, workbook);
        Assert.Equal("Name,Qty\r\nAlpha,1\r\n\"Beta, Inc\",2\r\n", Text(Run(book, workbook, DataFormat.Csv)));
    }

    [Fact]
    public void ANamedSheetBecomesTsvAndOtherwiseTheFirstSheetIs() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(stream)) {
            document.AddSheet("First").Cell(1, 1).Value("A");
            ExcelSheet second = document.AddSheet("Second");
            second.Cell(1, 1).Value("Name");
            second.Cell(2, 1).Value("Beta");
            document.Save();
        }

        byte[] book = stream.ToArray();
        Assert.Equal("Name\nBeta\n", Text(Run(book, DataFormat.Xlsx, DataFormat.Tsv, new DataConversionOptions { Sheet = "second" })));
        Assert.Equal("A\n", Text(Run(book, DataFormat.Xlsx, DataFormat.Tsv)));
        var missing = Assert.Throws<OfficeConversionException>(() => Run(book, DataFormat.Xlsx, DataFormat.Csv, new DataConversionOptions { Sheet = "Third" }));
        Assert.Contains("First, Second", missing.Message);
    }

    [Fact]
    public void HeaderlessCsvWritesNoHeaderRowAndHeaderlessCsvOutputReadsTheFirstRowAsData() {
        var headerless = new DataConversionOptions { CsvReader = new CsvLoadOptions { HasHeaderRow = false } };
        byte[] book = Run(Text("Alpha,1\r\nBeta,2\r\n"), DataFormat.Csv, DataFormat.Xlsx, headerless);
        using (ExcelDocument document = ExcelDocument.Load(new MemoryStream(book))) {
            Assert.True(document.Sheets[0].TryGetCellText(1, 1, out string? first));
            Assert.Equal("Alpha", first);
        }

        var noHeader = new DataConversionOptions { CsvWriter = new CsvSaveOptions { IncludeHeaderRow = false } };
        Assert.Equal("Alpha,1\r\nBeta,2\r\n", Text(Run(book, DataFormat.Xlsx, DataFormat.Csv, noHeader)));
    }

    [Theory]
    [InlineData(DataFormat.Tsv, false)]
    [InlineData(DataFormat.Json, true)]
    [InlineData(DataFormat.Json, false)]
    public void SkippedInputRowsAreReportedOnceAndStrictOutputIsNotPublished(DataFormat target, bool infer) {
        byte[] source = Text("Name,Value\nAlpha,1\nBroken,\"one\"two\nBeta,2\n");
        var options = new DataConversionOptions {
            InferTypes = infer,
            CsvReader = new CsvLoadOptions { QuoteParsingMode = CsvQuoteParsingMode.Strict, ParseErrorAction = CsvParseErrorAction.SkipRow }
        };
        using var output = new MemoryStream();
        OfficeConversionReport report = DataConversion.Convert(new MemoryStream(source), DataFormat.Csv, output, target, options);
        Assert.Contains("Alpha", Text(output.ToArray()));
        Assert.Contains("Beta", Text(output.ToArray()));
        Assert.DoesNotContain("Broken", Text(output.ToArray()));
        OfficeDiagnostic skipped = Assert.Single(report.Diagnostics, item => item.Code == "CSV_RECORD_SKIPPED");
        Assert.Equal(OfficeConversionLossKind.Omission, skipped.LossKind);
        Assert.Equal("line 3", skipped.Location);

        options.LossPolicy = OfficeLossPolicy.Fail;
        byte[] original = Text("original");
        using var previous = new MemoryStream(original.ToArray());
        Assert.Throws<OfficeConversionException>(() => DataConversion.Convert(new MemoryStream(source), DataFormat.Csv, previous, target, options));
        Assert.Equal(original, previous.ToArray());
        using var forward = new ForwardOnlyStream(new byte[512]);
        Assert.Throws<OfficeConversionException>(() => DataConversion.Convert(new MemoryStream(source), DataFormat.Csv, forward, target, options));
        Assert.Equal(0, forward.Position);

        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".csv");
        string destination = Path.ChangeExtension(path, target == DataFormat.Tsv ? ".tsv" : ".json");
        try {
            File.WriteAllBytes(path, source);
            File.WriteAllBytes(destination, original);
            Assert.Throws<OfficeConversionException>(() => DataConversion.Convert(path, destination, options));
            Assert.Equal(original, File.ReadAllBytes(destination));
        } finally {
            File.Delete(path);
            File.Delete(destination);
        }
    }

    [Fact]
    public void MaterializedCsvCarriesEverySkippedRecordOnceThroughInference() {
        var reader = new CsvLoadOptions { QuoteParsingMode = CsvQuoteParsingMode.Strict, ParseErrorAction = CsvParseErrorAction.SkipRow };
        using var csv = CsvDocument.Parse("Id,Name\n1,a\n2,\"b\"x\n3,c\n4,\"d\"x\n", reader);
        using var output = new MemoryStream();
        OfficeConversionReport report = csv.SaveAsJson(output, new DataConversionOptions { InferTypes = true });
        OfficeDiagnostic skipped = Assert.Single(report.Diagnostics, item => item.Code == "CSV_RECORD_SKIPPED");
        Assert.Equal("line 3; line 5", skipped.Location);
        byte[] previous = output.ToArray();
        Assert.Throws<OfficeConversionException>(() => csv.SaveAsJson(output, new DataConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(previous, output.ToArray());
    }

    [Theory]
    [InlineData(DataFormat.Json, true)]
    [InlineData(DataFormat.Xml, false)]
    [InlineData(DataFormat.Yaml, true)]
    [InlineData(DataFormat.Toml, false)]
    public void StructuredOutputRejectsWideSourceTables(DataFormat target, bool infer) {
        var options = new DataConversionOptions { InferTypes = infer, MaxColumns = 1 };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => Run(Text("a,b\n1,2\n"), DataFormat.Csv, target, options));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WorkbookProviderUsesEachSheetsHeaderAndChecksLaterWidths(bool firstHeader) {
        using var first = new System.Data.DataTable();
        first.Columns.Add("Header");
        first.Rows.Add("First");
        using var empty = first.Clone();
        using var last = first.Clone();
        last.Columns.Add("More");
        last.Rows.Add("Last", "Extra");
        using var a = first.CreateDataReader();
        using var b = empty.CreateDataReader();
        using var c = last.CreateDataReader();
        using var output = new MemoryStream();
        ExcelDataFormats.Provider.Write(output, "xlsx", new[] {
            new OfficeTable("First", a, firstHeader),
            new OfficeTable("Empty", b, !firstHeader),
            new OfficeTable("Last", c, !firstHeader)
        }, default);
        byte[] workbook = output.ToArray();
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook));
        Assert.Equal(firstHeader ? "Header" : "First", document["First"].Cell(1, 1).GetValue<string>());
        Assert.Equal("First", document["First"].Cell(firstHeader ? 2 : 1, 1).GetValue<string>());
        Assert.Equal(firstHeader ? null : "Header", document["Empty"].Cell(1, 1).GetValue().Value);
        Assert.Equal(firstHeader ? "Last" : "Header", document["Last"].Cell(1, 1).GetValue<string>());
        Assert.Equal("Last", document["Last"].Cell(firstHeader ? 1 : 2, 1).GetValue<string>());
        Assert.Equal("Extra", document["Last"].Cell(firstHeader ? 1 : 2, 2).GetValue<string>());
        var options = new DataConversionOptions { MaxColumns = 1, InferTypes = firstHeader };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => Run(workbook, DataFormat.Xlsx, DataFormat.Json, options));
    }

    [Fact]
    public void CsvBecomesTsvWithoutRetypingFields() {
        string tsv = Text(Run(Text("id,note\r\n007,\"a,b\"\r\n"), DataFormat.Csv, DataFormat.Tsv));
        Assert.Equal("id\tnote\n007\ta,b\n", tsv);
    }

    [Fact]
    public void AWorkbookReadsFromAForwardOnlyStream() {
        byte[] book = Run(Text("Name\r\nAlpha\r\n"), DataFormat.Csv, DataFormat.Xlsx);
        using var output = new MemoryStream();
        DataConversion.Convert(new ForwardOnlyStream(book), DataFormat.Xlsx, output, DataFormat.Json, WithProviders());
        Assert.Equal("""[{"Name":"Alpha"}]""", Text(output.ToArray()).Replace(" ", "").Replace("\n", "").Replace("\r", ""));
    }

    [Fact]
    public void WorkbookToWorkbookKeepsEverySheetAndRejectsASelection() {
        byte[] book = Run(Text("Name\r\nAlpha\r\n"), DataFormat.Csv, DataFormat.Xlsx);
        byte[] binary = Run(book, DataFormat.Xlsx, DataFormat.Xlsb);
        Assert.Equal("Name\r\nAlpha\r\n", Text(Run(binary, DataFormat.Xlsb, DataFormat.Csv)));

        using var ods = new MemoryStream();
        OfficeConversionReport across = DataConversion.Convert(new MemoryStream(book), DataFormat.Xlsx, ods, DataFormat.Ods, WithProviders());
        Assert.Contains(across.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal("Name\r\nAlpha\r\n", Text(Run(ods.ToArray(), DataFormat.Ods, DataFormat.Csv)));
        Assert.Throws<OfficeConversionException>(() => Run(book, DataFormat.Xlsx, DataFormat.Xls, new DataConversionOptions { Sheet = "Data" }));
    }

    [Fact]
    public void WorkbookToWorkbookCopiesTheFirstRowAsValues() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(stream)) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 2).Value(1);
            sheet.Cell(2, 1).Value("a");
            sheet.Cell(2, 2).Value("b");
            document.Save();
        }

        byte[] ods = Run(stream.ToArray(), DataFormat.Xlsx, DataFormat.Ods);
        var noHeader = new DataConversionOptions { CsvWriter = new CsvSaveOptions { IncludeHeaderRow = false } };
        Assert.Equal("1,1\r\na,b\r\n", Text(Run(ods, DataFormat.Ods, DataFormat.Csv, noHeader)));
        Assert.Throws<OfficeConversionException>(() => Run(stream.ToArray(), DataFormat.Xlsx, DataFormat.Ods, new DataConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void TsvBecomesCsvWithItsHeaderFieldsUnchanged() {
        Assert.Equal(",A,A\r\n1,2,3\r\n", Text(Run(Text("\tA\tA\n1\t2\t3\n"), DataFormat.Tsv, DataFormat.Csv)));

        // A comment the caller asks to skip is skipped before the header, and a header equal to the null marker keeps its name.
        var reader = OfficeIMO.Csv.CsvProfiles.CreateLoadOptions(OfficeIMO.Csv.CsvProfile.Tsv);
        reader.NullValue = "NA";
        reader.SkipCommentRowsBeforeHeader = true;
        Assert.Equal("NA,B\r\n1,2\r\n", Text(Run(Text("#export\nNA\tB\n1\t2\n"), DataFormat.Tsv, DataFormat.Csv,
            new DataConversionOptions { CsvReader = reader })));
    }

    [Fact]
    public void AWorkbookFormatWithoutAProviderNamesThePackageToAdd() {
        var excel = Assert.Throws<NotSupportedException>(() =>
            DataConversion.Convert(new MemoryStream(Text("a\r\n1\r\n")), DataFormat.Csv, new MemoryStream(), DataFormat.Xlsx));
        Assert.Contains("OfficeIMO.Data.Conversions.Excel", excel.Message);
        var ods = Assert.Throws<NotSupportedException>(() =>
            DataConversion.Convert(new MemoryStream(Text("a\r\n1\r\n")), DataFormat.Csv, new MemoryStream(), DataFormat.Ods,
                new DataConversionOptions { Formats = { ExcelDataFormats.Provider } }));
        Assert.Contains("OfficeIMO.Excel.OpenDocument", ods.Message);
    }

    [Fact]
    public void FileConversionTakesFormatsFromExtensions() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-workbook-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string csv = Path.Combine(directory, "in.csv"), xlsb = Path.Combine(directory, "out.xlsb"), tsv = Path.Combine(directory, "back.tsv");
            File.WriteAllText(csv, "Name,Qty\r\nAlpha,1\r\n");
            DataConversion.Convert(csv, xlsb, WithProviders());
            OfficeConversionReport report = DataConversion.Convert(xlsb, tsv, WithProviders());
            Assert.Equal(Path.GetFullPath(tsv), report.OutputPath);
            Assert.Equal("Name\tQty\nAlpha\t1\n", File.ReadAllText(tsv));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void SupportedExtensionsFollowTheProvidersAndSheetsOpenThroughThem() {
        IReadOnlyList<string> textOnly = DataConversion.SupportedExtensions();
        Assert.Contains(".json", textOnly);
        Assert.DoesNotContain(".ods", textOnly);
        Assert.False(DataConversion.IsSupported(DataFormat.Xlsx));

        IReadOnlyList<string> output = DataConversion.SupportedExtensions(WithProviders(), output: true);
        Assert.Contains(".ods", output);
        Assert.DoesNotContain(".xlsm", output);
        Assert.Contains(".xlsm", DataConversion.SupportedExtensions(WithProviders()));

        byte[] book = Run(Text("{\"First\":[{\"Qty\":1}],\"Second\":[{\"Qty\":2}]}"), DataFormat.Json, DataFormat.Ods);
        Assert.Equal(new[] { "First", "Second" }, DataConversion.ReadSheetNames(new MemoryStream(book), DataFormat.Ods, WithProviders()));
        using DbDataReader rows = DataConversion.OpenSheet(new MemoryStream(book), DataFormat.Ods,
            WithProviders(new DataConversionOptions { Sheet = "second", InferTypes = true }));
        Assert.Equal("Qty", rows.GetName(0));
        Assert.NotEqual(typeof(object), rows.GetFieldType(0));
        Assert.True(rows.Read());
        Assert.Equal(2d, System.Convert.ToDouble(rows.GetValue(0), System.Globalization.CultureInfo.InvariantCulture));
    }

    [Fact]
    public void FileConversionRefusesToWriteAMacroOrTemplateExtension() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-workbook-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string csv = Path.Combine(directory, "in.csv"), xlsm = Path.Combine(directory, "out.xlsm");
            File.WriteAllText(csv, "Name\r\nAlpha\r\n");
            Assert.Throws<NotSupportedException>(() => DataConversion.Convert(csv, xlsm, WithProviders()));
            Assert.False(File.Exists(xlsm));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void ATemplateConvertedToXlsxBecomesAPlainWorkbook() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-workbook-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string template = Path.Combine(directory, "in.xltx"), xlsx = Path.Combine(directory, "out.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(template)) {
                document.AddSheet("Data").Cell(1, 1).Value("Alpha");
                document.Save();
            }

            DataConversion.Convert(template, xlsx, WithProviders());
            using var archive = new System.IO.Compression.ZipArchive(File.OpenRead(xlsx));
            using var reader = new StreamReader(archive.GetEntry("[Content_Types].xml")!.Open());
            string types = reader.ReadToEnd();
            Assert.Contains("spreadsheetml.sheet.main+xml", types);
            Assert.DoesNotContain("template", types);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void AMacroWorkbookConvertedToXlsxDropsItsVbaAndReportsTheLoss() {
        string source = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "inert-macro-control.xlsm");
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-workbook-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string xlsx = Path.Combine(directory, "out.xlsx");
            OfficeConversionReport report = DataConversion.Convert(source, xlsx, WithProviders());

            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "excel-vba-project-removed" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            using (var archive = new System.IO.Compression.ZipArchive(File.OpenRead(xlsx))) {
                Assert.DoesNotContain(archive.Entries, entry => entry.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase));
                using var reader = new StreamReader(archive.GetEntry("[Content_Types].xml")!.Open());
                Assert.Contains("spreadsheetml.sheet.main+xml", reader.ReadToEnd());
            }
            using ExcelDocument reopened = ExcelDocument.Load(xlsx);
            Assert.False(reopened.HasVbaProject);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private sealed class ForwardOnlyStream : MemoryStream {
        public ForwardOnlyStream(byte[] buffer) : base(buffer) { }
        public override bool CanSeek => false;
        public override long Position { get => base.Position; set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
    }
}
