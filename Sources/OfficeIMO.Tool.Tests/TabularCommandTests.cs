using Xunit;
using OfficeIMO.Tool.Commands.Tabular;
using OfficeIMO.Excel;
using System.IO.Compression;

namespace OfficeIMO.Tool.Tests;

public sealed class TabularCommandTests {
    [Fact]
    public async Task TabularCliConvertsOdsAndDataFormatsThroughTheRegisteredProviders() {
        Assert.Contains("ods", TabularCommand.InputExtensions());
        Assert.Contains("json", TabularCommand.OutputExtensions());
        string directory = CreateTestDirectory();
        string jsonPath = Path.Combine(directory, "input.json");
        string odsPath = Path.Combine(directory, "book.ods");
        string tsvPath = Path.Combine(directory, "back.tsv");
        await File.WriteAllTextAsync(jsonPath, "{\"Orders\":[{\"Id\":1,\"Name\":\"Alpha\"}]}");

        try {
            (int convertExit, _, string convertError) = await RunAsync("tabular", "convert", jsonPath, odsPath);
            Assert.Equal(string.Empty, convertError);
            Assert.Equal((int)OfficeImoToolExitCode.Success, convertExit);

            (int sheetsExit, string sheets, _) = await RunAsync("tabular", "sheets", odsPath);
            Assert.Equal((int)OfficeImoToolExitCode.Success, sheetsExit);
            Assert.Equal("Orders", sheets.Trim());

            (int schemaExit, string schema, _) = await RunAsync("tabular", "schema", odsPath, "--sheet", "1");
            Assert.Equal((int)OfficeImoToolExitCode.Success, schemaExit);
            Assert.Contains("0\tId\t", schema, StringComparison.Ordinal);

            (int backExit, _, _) = await RunAsync("tabular", "convert", odsPath, tsvPath);
            Assert.Equal((int)OfficeImoToolExitCode.Success, backExit);
            Assert.Equal("Id\tName\n1\tAlpha\n", await File.ReadAllTextAsync(tsvPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    [InlineData(".xls")]
    public async Task TabularCliConvertsCsvAndListsTheGeneratedSheet(string workbookExtension) {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string workbookPath = Path.Combine(directory, "output" + workbookExtension);
        await File.WriteAllTextAsync(csvPath, "Id,Name,Amount\n1,Alpha,12.5\n2,Beta,20\n");

        try {
            (int convertExit, string convertOutput, string convertError) = await RunAsync(
                "tabular", "convert", csvPath, workbookPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, convertExit);
            Assert.True(File.Exists(workbookPath));
            Assert.Contains("Converted to", convertOutput, StringComparison.Ordinal);
            Assert.Equal(string.Empty, convertError);

            (int sheetsExit, string sheetsOutput, string sheetsError) = await RunAsync(
                "tabular", "sheets", workbookPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, sheetsExit);
            Assert.Contains("Data", sheetsOutput, StringComparison.Ordinal);
            Assert.Equal(string.Empty, sheetsError);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task SheetSelectsByNameBeforePosition() {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "numbered.xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("2").Cell(1, 1).Value("Named");
                document.AddSheet("Summary").Cell(1, 1).Value("Second");
                document.Save(workbookPath);
            }

            (int namedExit, string named, string namedError) = await RunAsync("tabular", "schema", workbookPath, "--sheet", "2");
            Assert.True(namedExit == (int)OfficeImoToolExitCode.Success, namedError);
            Assert.Contains("Named", named, StringComparison.Ordinal);
            (int positionExit, string position, _) = await RunAsync("tabular", "schema", workbookPath, "--sheet", "summary");
            Assert.Equal((int)OfficeImoToolExitCode.Success, positionExit);
            Assert.Contains("Second", position, StringComparison.Ordinal);
            (int missingExit, _, string missing) = await RunAsync("tabular", "schema", workbookPath, "--sheet", "3");
            Assert.Equal((int)OfficeImoToolExitCode.Usage, missingExit);
            Assert.Contains("There is no sheet 3", missing, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    [InlineData(".xls")]
    public void SheetMetadataDiscoveryDoesNotDecodeSharedStringsOrStyles(string workbookExtension) {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "metadata" + workbookExtension);
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Inventory");
                sheet.Cell(1, 1).Value("Alpha");
                sheet.Cell(2, 1).Value("Beta");
                sheet.Cell(3, 1).Value("Gamma");
                document.Save(workbookPath);
            }

            IReadOnlyList<string> names = SheetNames(
                workbookPath,
                new ExcelReaderOptions {
                    MaxSharedStringItems = 1,
                    MaxSharedStringCharacters = 1,
                    MaxSharedStringItemCharacters = 1
                });

            Assert.Equal(new[] { "Inventory" }, names);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void SheetMetadataDiscoveryEnforcesCountAndCancellationLimits() {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "limits.xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("First");
                document.AddSheet("Second");
                document.Save(workbookPath);
            }

            OfficeLimitExceededException countError = Assert.Throws<OfficeLimitExceededException>(() =>
                SheetNames(
                    workbookPath,
                    new ExcelReaderOptions { MaxWorksheets = 1 }));
            Assert.Equal("excel", countError.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxWorksheets), countError.LimitName);
            Assert.Equal(1, countError.Limit);

            OfficeLimitExceededException partError = Assert.Throws<OfficeLimitExceededException>(() =>
                SheetNames(
                    workbookPath,
                    new ExcelReaderOptions { MaxMetadataPartBytes = 32 }));
            Assert.Equal("excel", partError.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxMetadataPartBytes), partError.LimitName);
            Assert.Equal(32, partError.Limit);

            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() =>
                SheetNames(
                    workbookPath,
                    cancellationToken: cancellation.Token));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task SheetMetadataDiscoverySupportsPercentEncodedOpcTargets() {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "encoded-target.xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("Encoded Target");
                document.Save(workbookPath);
            }

            await RenameZipEntryAsync(
                workbookPath,
                "xl/worksheets/sheet1.xml",
                "xl/worksheets/My Sheet.xml");
            await ReplaceZipEntryTextAsync(
                workbookPath,
                "xl/_rels/workbook.xml.rels",
                static xml => xml.Replace(
                    "worksheets/sheet1.xml",
                    "worksheets/My%20Sheet.xml",
                    StringComparison.Ordinal));
            await ReplaceZipEntryTextAsync(
                workbookPath,
                "[Content_Types].xml",
                static xml => xml.Replace(
                    "/xl/worksheets/sheet1.xml",
                    "/xl/worksheets/My%20Sheet.xml",
                    StringComparison.Ordinal));

            Assert.Equal(
                new[] { "Encoded Target" },
                SheetNames(workbookPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void XlsbMetadataLimitDoesNotApplyToUnusedWorksheetParts() {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "large-sheet.xlsb");
        const int MetadataLimit = 2 * 1024;
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Inventory");
                for (int row = 1; row <= 500; row++) {
                    sheet.Cell(row, 1).Value("Value " + row);
                }
                document.Save(workbookPath);
            }
            using (ZipArchive archive = ZipFile.OpenRead(workbookPath)) {
                ZipArchiveEntry worksheet = archive.Entries.Single(
                    static entry => entry.FullName.EndsWith("/worksheets/sheet1.bin", StringComparison.OrdinalIgnoreCase));
                Assert.True(worksheet.Length > MetadataLimit);
            }

            Assert.Equal(
                new[] { "Inventory" },
                SheetNames(
                    workbookPath,
                    new ExcelReaderOptions { MaxMetadataPartBytes = MetadataLimit }));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliReportsInferredSchemaAndStreamsWorkbookBackToTsv() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string workbookPath = Path.Combine(directory, "output.xlsx");
        string tsvPath = Path.Combine(directory, "roundtrip.tsv");
        await File.WriteAllTextAsync(csvPath, "Id,Name,Active\n1,Alpha,true\n2,Beta,false\n");

        try {
            Assert.Equal(
                (int)OfficeImoToolExitCode.Success,
                (await RunAsync("tabular", "convert", csvPath, workbookPath)).ExitCode);

            (int schemaExit, string schemaOutput, string schemaError) = await RunAsync(
                "tabular", "schema", workbookPath, "--sheet", "Data");
            Assert.Equal((int)OfficeImoToolExitCode.Success, schemaExit);
            Assert.Contains("ordinal\tname\ttype", schemaOutput, StringComparison.Ordinal);
            Assert.Contains("0\tId\tnumber", schemaOutput, StringComparison.Ordinal);
            Assert.Contains("2\tActive\tboolean", schemaOutput, StringComparison.Ordinal);
            Assert.Equal(string.Empty, schemaError);

            (int roundtripExit, _, string roundtripError) = await RunAsync(
                "tabular", "convert", workbookPath, tsvPath, "--sheet", "Data");
            Assert.Equal((int)OfficeImoToolExitCode.Success, roundtripExit);
            Assert.Equal(string.Empty, roundtripError);
            string roundtrip = await File.ReadAllTextAsync(tsvPath);
            Assert.Contains("Id\tName\tActive", roundtrip, StringComparison.Ordinal);
            Assert.Contains("1\tAlpha\tTrue", roundtrip, StringComparison.OrdinalIgnoreCase);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliDoesNotReplaceExistingOutputWithoutForce() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string outputPath = Path.Combine(directory, "output.xlsx");
        await File.WriteAllTextAsync(csvPath, "Id\n1\n");
        await File.WriteAllTextAsync(outputPath, "sentinel");

        try {
            (int exitCode, _, string error) = await RunAsync(
                "tabular", "convert", csvPath, outputPath);

            Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
            Assert.Contains("--force", error, StringComparison.Ordinal);
            Assert.Equal("sentinel", await File.ReadAllTextAsync(outputPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliCopiesTheSameWorkbookFormatThroughAtomicOutput() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string sourcePath = Path.Combine(directory, "source.xls");
        string copyPath = Path.Combine(directory, "copy.xls");
        await File.WriteAllTextAsync(csvPath, "Id,Name\n1,Alpha\n");

        try {
            Assert.Equal(
                (int)OfficeImoToolExitCode.Success,
                (await RunAsync("tabular", "convert", csvPath, sourcePath)).ExitCode);

            (int copyExit, _, string copyError) = await RunAsync(
                "tabular", "convert", sourcePath, copyPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, copyExit);
            Assert.Equal(string.Empty, copyError);
            Assert.Equal(await File.ReadAllBytesAsync(sourcePath), await File.ReadAllBytesAsync(copyPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliConvertsBetweenWorkbookProvidersAndReportsTheValuesOnlyCopy() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string xlsxPath = Path.Combine(directory, "source.xlsx");
        string odsPath = Path.Combine(directory, "copy.ods");
        string tsvPath = Path.Combine(directory, "back.tsv");
        await File.WriteAllTextAsync(csvPath, "Id,Name\n1,Alpha\n");

        try {
            Assert.Equal((int)OfficeImoToolExitCode.Success, (await RunAsync("tabular", "convert", csvPath, xlsxPath)).ExitCode);

            (int exit, _, string error) = await RunAsync("tabular", "convert", xlsxPath, odsPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exit);
            Assert.Contains("DATA_WORKBOOK_VALUES_ONLY", error, StringComparison.Ordinal);
            Assert.Equal((int)OfficeImoToolExitCode.Success, (await RunAsync("tabular", "convert", odsPath, tsvPath)).ExitCode);
            Assert.Equal("Id\tName\n1\tAlpha\n", await File.ReadAllTextAsync(tsvPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliDelimitedConversionPreservesLexicalValues() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        string tsvPath = Path.Combine(directory, "output.tsv");
        await File.WriteAllTextAsync(
            csvPath,
            "Code,Flag,Date\n00123,TRUE,01/02/2026\n00007,false,2026-08-31\n");

        try {
            (int exitCode, _, string error) = await RunAsync(
                "tabular", "convert", csvPath, tsvPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            Assert.Equal(string.Empty, error);
            string converted = await File.ReadAllTextAsync(tsvPath);
            Assert.Contains("00123\tTRUE\t01/02/2026", converted, StringComparison.Ordinal);
            Assert.Contains("00007\tfalse\t2026-08-31", converted, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliKeepsInputAndOutputDelimitersIndependent() {
        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "pipe-input.csv");
        string defaultOutputPath = Path.Combine(directory, "default-output.csv");
        string explicitOutputPath = Path.Combine(directory, "explicit-output.csv");
        await File.WriteAllTextAsync(inputPath, "Id|Name\n1|Alpha\n");

        try {
            (int defaultExit, _, string defaultError) = await RunAsync(
                "tabular", "convert", inputPath, defaultOutputPath, "--delimiter", "|");
            Assert.Equal((int)OfficeImoToolExitCode.Success, defaultExit);
            Assert.Equal(string.Empty, defaultError);
            Assert.Contains("Id,Name", await File.ReadAllTextAsync(defaultOutputPath), StringComparison.Ordinal);

            (int explicitExit, _, string explicitError) = await RunAsync(
                "tabular", "convert", inputPath, explicitOutputPath,
                "--delimiter", "|", "--output-delimiter", ";");
            Assert.Equal((int)OfficeImoToolExitCode.Success, explicitExit);
            Assert.Equal(string.Empty, explicitError);
            Assert.Contains("Id;Name", await File.ReadAllTextAsync(explicitOutputPath), StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("--delimiter")]
    [InlineData("--output-delimiter")]
    public async Task TabularCliRejectsTheCsvQuoteCharacterAsDelimiter(string option) {
        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "input.csv");
        string outputPath = Path.Combine(directory, "output.csv");
        await File.WriteAllTextAsync(inputPath, "Id,Name\n1,Alpha\n");

        try {
            (int exitCode, _, string error) = await RunAsync(
                "tabular", "convert", inputPath, outputPath, option, "\"");

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains("quote", error, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(outputPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("--delimiter", "\r")]
    [InlineData("--delimiter", "\n")]
    [InlineData("--output-delimiter", "\r")]
    [InlineData("--output-delimiter", "\n")]
    public async Task TabularCliRejectsRecordSeparatorsAsDelimiters(string option, string delimiter) {
        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "input.csv");
        string outputPath = Path.Combine(directory, "output.csv");
        await File.WriteAllTextAsync(inputPath, "Id,Name\n1,Alpha\n");

        try {
            (int exitCode, _, string error) = await RunAsync(
                "tabular", "convert", inputPath, outputPath, option, delimiter);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains("record separator", error, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(outputPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliClassifiesLockedInputAsDocumentedIoFailure() {
        if (!OperatingSystem.IsWindows()) return;

        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "locked.xlsx");
        using (ExcelDocument document = ExcelDocument.Create()) {
            document.AddSheet("Data");
            document.Save(inputPath);
        }

        try {
            await using (var locked = new FileStream(
                inputPath,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None)) {
                (int exitCode, _, string error) = await RunAsync(
                    "tabular", "schema", inputPath);

                Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exitCode);
                Assert.Contains("I/O failed", error, StringComparison.OrdinalIgnoreCase);
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliHonorsTheTsvDelimiterWhenFieldsContainCommas() {
        string directory = CreateTestDirectory();
        string tsvPath = Path.Combine(directory, "input.tsv");
        await File.WriteAllTextAsync(tsvPath, "Person,Display\tAge\nAlice,Smith\t42\n");

        try {
            (int exitCode, string output, string error) = await RunAsync(
                "tabular", "schema", tsvPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            Assert.Equal(string.Empty, error);
            Assert.Contains("0\tPerson,Display\tstring", output, StringComparison.Ordinal);
            Assert.Contains("1\tAge\t", output, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliEscapesSchemaControlCharactersWithoutAddingRows() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        await File.WriteAllTextAsync(
            csvPath,
            "\"Name\tPart\",\"Line\r\nBreak\",\"Slash\\Path\"\r\nOne,Two,Three\r\n");

        try {
            (int exitCode, string output, string error) = await RunAsync(
                "tabular", "schema", csvPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            Assert.Equal(string.Empty, error);
            Assert.Contains("0\tName\\tPart\tstring", output, StringComparison.Ordinal);
            Assert.Contains("1\tLine\\r\\nBreak\tstring", output, StringComparison.Ordinal);
            Assert.Contains("2\tSlash\\\\Path\tstring", output, StringComparison.Ordinal);
            Assert.Equal(4, output.Split('\n', StringSplitOptions.RemoveEmptyEntries).Length);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliListsSheetMetadataWithoutOpeningTheFirstWorksheet() {
        string directory = CreateTestDirectory();
        string workbookPath = Path.Combine(directory, "broken-first-sheet.xlsx");
        using (ExcelDocument document = ExcelDocument.Create()) {
            document.AddSheet("BrokenData");
            document.AddSheet("MetadataOnly");
            document.Save(workbookPath);
        }
        using (ZipArchive archive = ZipFile.Open(workbookPath, ZipArchiveMode.Update)) {
            ZipArchiveEntry worksheet = archive.GetEntry("xl/worksheets/sheet1.xml")
                ?? throw new InvalidDataException("The test workbook does not contain its first worksheet part.");
            worksheet.Delete();
            worksheet = archive.CreateEntry("xl/worksheets/sheet1.xml");
            await using Stream stream = worksheet.Open();
            await using var writer = new StreamWriter(stream, new System.Text.UTF8Encoding(false));
            await writer.WriteAsync("<worksheet");
        }
        await ReplaceZipEntryTextAsync(
            workbookPath,
            "xl/workbook.xml",
            static xml => xml.Replace(
                "name=\"MetadataOnly\"",
                "name=\"MetadataOnly&#10;Injected\"",
                StringComparison.Ordinal));

        try {
            (int exitCode, string output, string error) = await RunAsync(
                "tabular", "sheets", workbookPath);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            Assert.Equal(string.Empty, error);
            Assert.Equal(
                new[] { "BrokenData", "MetadataOnly\\nInjected" },
                output.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task SameFormatCopyObservesCancellationDuringStagedIo() {
        string directory = CreateTestDirectory();
        string sourcePath = Path.Combine(directory, "source.xlsx");
        string stagedPath = Path.Combine(directory, "staged.xlsx");
        await File.WriteAllBytesAsync(sourcePath, new byte[1024 * 1024]);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        try {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                TabularCommand.CopyFileAsync(sourcePath, stagedPath, cancellation.Token));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliRejectsUnsupportedWorkbookOutputAndCsvSheetSelection() {
        string directory = CreateTestDirectory();
        string csvPath = Path.Combine(directory, "input.csv");
        await File.WriteAllTextAsync(csvPath, "Id\n1\n");

        try {
            (int outputExit, _, string outputError) = await RunAsync(
                "tabular", "convert", csvPath, Path.Combine(directory, "output.xlsm"));
            Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, outputExit);
            Assert.Contains("XLSX", outputError, StringComparison.Ordinal);

            (int sheetExit, _, string sheetError) = await RunAsync(
                "tabular", "schema", csvPath, "--sheet", "Data");
            Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, sheetExit);
            Assert.Contains("workbook input", sheetError, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliReportsAMissingSheetAsAUsageErrorListingTheWorkbookSheets() {
        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "input.xlsx");
        string outputPath = Path.Combine(directory, "output.csv");
        using (ExcelDocument document = ExcelDocument.Create()) {
            document.AddSheet("Data");
            document.AddSheet("Totals");
            document.Save(inputPath);
        }

        try {
            (int exitCode, _, string error) = await RunAsync("tabular", "convert", inputPath, outputPath, "--sheet", "Missing");

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains("Sheet 'Missing' was not found. The workbook has: Data, Totals.", error, StringComparison.Ordinal);
            Assert.False(File.Exists(outputPath));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TabularCliRejectsOptionsThatWorkbookToWorkbookConversionWouldIgnore() {
        string directory = CreateTestDirectory();
        string inputPath = Path.Combine(directory, "input.xlsx");
        using (ExcelDocument document = ExcelDocument.Create()) {
            document.AddSheet("Data");
            document.Save(inputPath);
        }

        try {
            foreach (string[] option in new[] {
                         new[] { "--no-header" },
                         new[] { "--delimiter", ";" },
                         new[] { "--output-delimiter", ";" }
                     }) {
                string outputPath = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".xlsb");
                string[] arguments = new[] { "tabular", "convert", inputPath, outputPath }
                    .Concat(option)
                    .ToArray();
                (int exitCode, _, string error) = await RunAsync(arguments);

                Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exitCode);
                Assert.Contains(option[0], error, StringComparison.Ordinal);
                Assert.False(File.Exists(outputPath));
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static IReadOnlyList<string> SheetNames(string path, ExcelReaderOptions? options = null, CancellationToken cancellationToken = default) {
        using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(path, options, cancellationToken);
        return reader.SheetNames;
    }

    private static string CreateTestDirectory() {
        string directory = Path.Combine(
            Path.GetTempPath(),
            "OfficeIMO.Tool.Tests",
            Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        return directory;
    }

    private static async Task ReplaceZipEntryTextAsync(
        string packagePath,
        string entryName,
        Func<string, string> replace) {
        using ZipArchive archive = ZipFile.Open(packagePath, ZipArchiveMode.Update);
        ZipArchiveEntry entry = archive.GetEntry(entryName)
            ?? throw new InvalidDataException("The test package does not contain '" + entryName + "'.");
        string contents;
        await using (Stream input = entry.Open()) {
            using var reader = new StreamReader(input, Encoding.UTF8, detectEncodingFromByteOrderMarks: true, leaveOpen: true);
            contents = await reader.ReadToEndAsync();
        }
        entry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(entryName);
        await using Stream output = replacement.Open();
        await using var writer = new StreamWriter(output, new UTF8Encoding(false));
        await writer.WriteAsync(replace(contents));
    }

    private static async Task RenameZipEntryAsync(
        string packagePath,
        string existingEntryName,
        string replacementEntryName) {
        using ZipArchive archive = ZipFile.Open(packagePath, ZipArchiveMode.Update);
        ZipArchiveEntry entry = archive.GetEntry(existingEntryName)
            ?? throw new InvalidDataException("The test package does not contain '" + existingEntryName + "'.");
        using var buffer = new MemoryStream();
        await using (Stream input = entry.Open()) {
            await input.CopyToAsync(buffer);
        }
        entry.Delete();
        ZipArchiveEntry replacement = archive.CreateEntry(replacementEntryName);
        buffer.Position = 0;
        await using Stream output = replacement.Open();
        await buffer.CopyToAsync(output);
    }

    private static async Task<(int ExitCode, string Output, string Error)> RunAsync(params string[] args) {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(args, input, output, error);
        return (exitCode, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
    }
}
