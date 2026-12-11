using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Tool.Commands.Access;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class AccessCommandTests {
    [Fact]
    public async Task InspectPrintsDeterministicJsonWithNativeApplicationInventory() {
        string input = Fixture("objects-ace12.accdb");
        var first = await RunAsync("inspect", input);
        var second = await RunAsync("inspect", input);
        Assert.Equal((int)OfficeImoToolExitCode.Success, first.ExitCode);
        Assert.Empty(first.Error);
        Assert.Equal(first.Output, second.Output);

        using JsonDocument result = JsonDocument.Parse(first.Output);
        JsonElement root = result.RootElement;
        Assert.Equal(1, root.GetProperty("schemaVersion").GetInt32());
        Assert.Equal("Ace12", root.GetProperty("profile").GetString());
        Assert.Equal("264e34b91f7de8aee68bdb0c02672c548716cf4d727bb3f3ae9cf73996a25223",
            root.GetProperty("sourceSha256").GetString());
        string?[] names = root.GetProperty("objects").EnumerateArray().Select(item => item.GetProperty("name").GetString()).ToArray();
        Assert.Contains("FixtureForm", names);
        Assert.Contains("FixtureReport", names);
        Assert.Contains("FixtureMacro", names);
    }

    [Fact]
    public async Task ExplicitInputByteLimitAllowsJet3BeyondTheDefaultPageLimit() {
        using var files = new WorkFiles();
        string input = files.PathFor("larger-jet3.mdb");
        const long inputBytes = (16_384L + 1) * 2048;
        File.Copy(Fixture("testV1997.mdb"), input);
        // Add unreferenced pages so only the physical input limit changes.
        using (FileStream database = File.OpenWrite(input)) database.SetLength(inputBytes);

        var defaults = await RunAsync("inspect", input);
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, defaults.ExitCode);
        Assert.Empty(defaults.Output);

        var allowed = await RunAsync("inspect", input, "--max-input-bytes", inputBytes.ToString(CultureInfo.InvariantCulture));
        Assert.Equal((int)OfficeImoToolExitCode.Success, allowed.ExitCode);
        Assert.Empty(allowed.Error);
        using JsonDocument result = JsonDocument.Parse(allowed.Output);
        Assert.Equal("Jet3", result.RootElement.GetProperty("profile").GetString());
        Assert.Contains(result.RootElement.GetProperty("objects").EnumerateArray(), item => item.GetProperty("name").GetString() == "Table1");

        var bounded = await RunAsync("inspect", input, "--max-input-bytes", (inputBytes - 1).ToString(CultureInfo.InvariantCulture));
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, bounded.ExitCode);
        Assert.Empty(bounded.Output);
    }

    [Theory]
    [InlineData(".csv")]
    [InlineData(".xlsx")]
    public async Task ExportTableWritesFormulaLikeTextSafelyAndRefusesAnExistingDestination(string extension) {
        using var files = new WorkFiles();
        string input = files.PathFor("inventory.accdb");
        CreateInventory(input, (1, "=1+2"), (2, "0002"));
        string output = files.PathFor("inventory" + extension);

        var exported = await RunAsync("export-table", input, "--table", "Items", "--output", output, "--max-rows", "2");
        Assert.Equal((int)OfficeImoToolExitCode.Success, exported.ExitCode);
        Assert.Empty(exported.Error);
        using JsonDocument result = JsonDocument.Parse(exported.Output);
        Assert.Equal("Items", result.RootElement.GetProperty("table").GetString());
        Assert.Equal(2, result.RootElement.GetProperty("rowsWritten").GetInt64());

        if (extension == ".csv") {
            string csv = await File.ReadAllTextAsync(output);
            Assert.Contains("1,'=1+2", csv, StringComparison.Ordinal);
            Assert.Contains("2,0002", csv, StringComparison.Ordinal);
        } else {
            using ZipArchive workbook = ZipFile.OpenRead(output);
            using Stream sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            XDocument xml = XDocument.Load(sheet);
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Empty(xml.Descendants(ns + "f"));
            Assert.Contains(xml.Descendants(ns + "t"), element => element.Value == "=1+2");
            Assert.Contains(xml.Descendants(ns + "t"), element => element.Value == "0002");
        }

        byte[] published = File.ReadAllBytes(output);
        var refused = await RunAsync("export-table", input, "--table", "Items", "--output", output);
        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, refused.ExitCode);
        Assert.Empty(refused.Output);
        Assert.Equal(published, File.ReadAllBytes(output));
    }

    [Theory]
    [InlineData("1", 1L, 1_000_000L)]
    [InlineData("1000001", 1_000_001L, 1_000_001L)]
    public void AttachmentExportKeepsNativeScanAllowanceForExplicitParentRowLimit(string limit, long parentLimit, long nativeLimit) {
        AccessArguments arguments = AccessArguments.Parse(["export-attachments", "inventory.accdb", "--table", "Structured",
            "--column", "Files", "--output", "attachments", "--max-rows", limit]);

        Assert.Equal(parentLimit, arguments.MaximumRows);
        Assert.Equal(nativeLimit, AccessCommand.CreateLoadOptions(arguments).MaxRows);
    }

    [Fact]
    public async Task ExportAttachmentsPublishesOnlyTheSelectedColumnAndListsItsArtifactHash() {
        using var files = new WorkFiles();
        string output = files.PathFor("attachments");

        var exported = await RunAsync("export-attachments", Fixture("values-ace.accdb"), "--table", "Structured",
            "--column", "Files", "--output", output, "--max-rows", "1", "--max-attachment-bytes", "256");
        Assert.Equal((int)OfficeImoToolExitCode.Success, exported.ExitCode);
        Assert.Empty(exported.Error);
        using JsonDocument result = JsonDocument.Parse(exported.Output);
        Assert.Equal(256, result.RootElement.GetProperty("totalBytes").GetInt64());
        JsonElement manifest = Assert.Single(result.RootElement.GetProperty("files").EnumerateArray());
        Assert.Equal("attachment-00000001.bin", manifest.GetProperty("fileName").GetString());
        Assert.Equal("synthetic.bin", manifest.GetProperty("originalName").GetString());
        string artifact = Assert.Single(Directory.GetFiles(output));
        Assert.Equal("attachment-00000001.bin", Path.GetFileName(artifact));
        const string expectedHash = "40aff2e9d2d8922e47afd4648e6967497158785fbd1da870e7110266bf944880";
        Assert.Equal(expectedHash, manifest.GetProperty("sha256").GetString());
        Assert.Equal(expectedHash, Convert.ToHexStringLower(SHA256.HashData(File.ReadAllBytes(artifact))));
    }

    [Fact]
    public async Task CompareReportsSelectedPrimaryKeyChangesWithoutWritingAFile() {
        using var files = new WorkFiles();
        string before = files.PathFor("before.accdb");
        string after = files.PathFor("after.accdb");
        CreateInventory(before, (1, "original"));
        CreateInventory(after, (1, "changed"), (2, "added"));

        var compared = await RunAsync("compare", before, after, "--table", "Items", "--max-rows", "2");
        Assert.Equal((int)OfficeImoToolExitCode.Success, compared.ExitCode);
        Assert.Empty(compared.Error);
        Assert.Equal(2, Directory.GetFiles(files.DirectoryPath).Length);
        using JsonDocument result = JsonDocument.Parse(compared.Output);
        Assert.Equal("Items", result.RootElement.GetProperty("comparedTable").GetString());
        var changes = result.RootElement.GetProperty("rowChanges").EnumerateArray().ToDictionary(
            item => item.GetProperty("key").GetString()!, item => item.GetProperty("change").GetString());
        Assert.Equal(2, changes.Count);
        Assert.Equal("modified", changes["1"]);
        Assert.Equal("added", changes["2"]);
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Access", name);

    [Fact]
    public async Task ConvertAssessesThenWritesANewDatabaseAndRefusesReplacement() {
        using var files = new WorkFiles();
        var input = files.PathFor("inventory.accdb");
        var output = files.PathFor("inventory.mdb");
        CreateInventory(input, (1, "Śląsk"));
        var original = File.ReadAllBytes(input);
        var plan = await RunAsync("convert", input, "--output", output, "--dry-run");
        Assert.Equal((int)OfficeImoToolExitCode.Success, plan.ExitCode);
        using var assessment = JsonDocument.Parse(plan.Output);
        Assert.True(assessment.RootElement.GetProperty("supported").GetBoolean());
        Assert.False(assessment.RootElement.GetProperty("written").GetBoolean());
        Assert.False(File.Exists(output));
        var save = await RunAsync("convert", input, "--output", output);
        Assert.Equal((int)OfficeImoToolExitCode.Success, save.ExitCode);
        using var report = JsonDocument.Parse(save.Output);
        Assert.True(report.RootElement.GetProperty("written").GetBoolean());
        Assert.False(report.RootElement.GetProperty("hasLoss").GetBoolean());
        using var database = AccessDocument.Load(output);
        Assert.Equal(AccessFormatProfile.Jet4, database.Profile);
        using var rows = database.Tables["Items"].OpenDataReader();
        Assert.True(rows.Read());
        Assert.Equal("Śląsk", rows["Name"]);
        await File.WriteAllBytesAsync(output, [42]);
        var conflict = await RunAsync("convert", input, "--output", output, "--allow-loss");
        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, conflict.ExitCode);
        Assert.Equal(new byte[] { 42 }, File.ReadAllBytes(output));
        Assert.Equal(original, File.ReadAllBytes(input));
    }

    [Fact]
    public async Task ConversionReportsUnsupportedApplicationStorageWithoutOutputEvenWithLossEnabled() {
        using var files = new WorkFiles();
        var output = files.PathFor("unsupported.mdb");
        var blocked = await RunAsync("convert", Fixture("objects-ace12.accdb"), "--output", output, "--allow-loss");
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, blocked.ExitCode);
        using var report = JsonDocument.Parse(blocked.Output);
        Assert.False(report.RootElement.GetProperty("supported").GetBoolean());
        Assert.False(report.RootElement.GetProperty("written").GetBoolean());
        Assert.NotEmpty(report.RootElement.GetProperty("diagnostics").EnumerateArray());
        Assert.False(File.Exists(output));
    }

    private static void CreateInventory(string path, params (int Id, string Name)[] rows) {
        using AccessDocument document = AccessDocument.Create();
        AccessTable items = document.Tables.Add("Items");
        items.Columns.Add("Id", AccessDataType.Int32);
        items.Columns.Add("Name", AccessDataType.ShortText, 50);
        items.Indexes.AddPrimaryKey("PK_Items", "Id");
        foreach (var row in rows) items.AppendRow(new AccessRowValues { ["Id"] = row.Id, ["Name"] = row.Name });
        document.Save(path);
    }

    private static async Task<(int ExitCode, string Output, string Error)> RunAsync(params string[] args) {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(["access", .. args], input, output, error);
        return (exitCode, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
    }

    private sealed class WorkFiles : IDisposable {
        internal string DirectoryPath { get; } = Path.Combine(Path.GetTempPath(), "OfficeIMO.Tool.Access.Tests", Guid.NewGuid().ToString("N"));

        internal WorkFiles() => Directory.CreateDirectory(DirectoryPath);
        internal string PathFor(string name) => Path.Combine(DirectoryPath, name);
        public void Dispose() => Directory.Delete(DirectoryPath, recursive: true);
    }
}
