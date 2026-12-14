using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Tool.Commands.Access;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;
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
            "--column", "Files", "--output-directory", "attachments", "--max-rows", limit]);

        Assert.Equal(parentLimit, arguments.MaximumRows);
        Assert.Equal(nativeLimit, AccessCommand.CreateLoadOptions(arguments).MaxRows);
    }

    [Fact]
    public async Task ExportAttachmentsPublishesOnlyTheSelectedColumnAndListsItsArtifactHash() {
        using var files = new WorkFiles();
        string output = files.PathFor("attachments");

        var exported = await RunAsync("export-attachments", Fixture("values-ace.accdb"), "--table", "Structured",
            "--column", "Files", "--output-directory", output, "--max-rows", "1", "--max-attachment-bytes", "256");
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

    [Fact]
    public async Task AgentReadsInventoryAndConvertsInBothDirectionsInsideAuthorizedRootsOnly() {
        using var files = new WorkFiles();
        var service = new OfficeImoAgentService(new AgentPathPolicy([files.DirectoryPath]));
        string input = files.PathFor("inventory.accdb");
        string mdb = files.PathFor("stage.mdb");
        string copy = files.PathFor("converted.accdb");
        CreateInventory(input, (1, "Śląsk"));
        var result = await service.InspectAsync(input);
        Assert.Equal("Access", result.Kind, ignoreCase: true);
        Assert.DoesNotContain("Śląsk", AgentJson.Serialize(result));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => service.ConvertAsync(input,
            Path.Combine(files.DirectoryPath, "..", "forbidden.mdb"), "mdb"));
        var converted = await service.ConvertAsync(input, mdb, "mdb");
        Assert.True(converted.Workflow?.Status == OfficeWorkflowStatus.Completed, converted.Workflow?.Summary);
        Assert.Equal(new FileInfo(mdb).Length, converted.LengthBytes);
        var back = await service.ConvertAsync(mdb, copy, "accdb");
        Assert.True(back.Workflow?.Status == OfficeWorkflowStatus.Completed, back.Workflow?.Summary);
        using var document = AccessDocument.Load(copy);
        Assert.Equal(AccessFormatProfile.Ace12, document.Profile);
        using var rows = document.Tables["Items"].OpenDataReader();
        Assert.True(rows.Read());
        Assert.Equal("Śląsk", rows.GetString(1));
        string denied = files.PathFor("denied.mdb");
        File.WriteAllText(Path.ChangeExtension(input, ".laccdb"), "locked");
        var locked = await service.ConvertAsync(input, denied, "mdb");
        Assert.NotEqual(OfficeWorkflowStatus.Completed, locked.Workflow!.Status);
        Assert.False(File.Exists(denied));
    }

    [Fact]
    public async Task EditValidatesTheEntireBatchAndPublishesOnlyAfterAnExactPreview() {
        using var files = new WorkFiles();
        string source = files.PathFor("inventory.accdb"), copy = files.PathFor("edited.accdb");
        string changes = files.PathFor("changes.json");
        CreateInventory(source, (1, "Original"), (2, "Remove"));
        byte[] before = File.ReadAllBytes(source);
        const string json = """
            [{"table":"Items","operation":"update","key":1,"values":{"Name":"Gdańsk"}},
             {"table":"Items","operation":"delete","key":2},
             {"table":"Items","operation":"insert","key":3,"values":{"Name":"New"}}]
            """;
        await File.WriteAllTextAsync(changes, json);
        var plan = await RunAsync("edit", source, "--changes", changes, "--output", copy, "--dry-run");
        Assert.True(plan.ExitCode == 0, plan.Error);
        Assert.False(File.Exists(copy));
        Assert.DoesNotContain("Gdańsk", plan.Output);
        var agent = new OfficeImoAgentService(new AgentPathPolicy([files.DirectoryPath]));
        var preview = await agent.EditAccessAsync(source, copy, json, null, default);
        Assert.False(preview.Result.Written);
        Assert.False(File.Exists(copy));
        await Assert.ThrowsAsync<AgentUsageException>(() => agent.EditAccessAsync(source, copy,
            json.Replace("New", "Altered"), preview.PreviewToken, default));
        Assert.False(File.Exists(copy));
        var lockFile = Path.ChangeExtension(copy, ".laccdb");
        File.WriteAllText(lockFile, "locked");
        await Assert.ThrowsAsync<AgentUsageException>(() => agent.EditAccessAsync(source, copy, json, preview.PreviewToken, default));
        Assert.False(File.Exists(copy));
        File.Delete(lockFile);
        var committed = await agent.EditAccessAsync(source, copy, json, preview.PreviewToken, default);
        Assert.True(committed.Result.Written);
        Assert.Equal(1, committed.Result.Deletes);
        Assert.Equal(before, File.ReadAllBytes(source));
        var csv = files.PathFor("cities.csv");
        var exported = await agent.ExportAccessAsync(copy, csv, "Items", null, 2, default);
        Assert.Equal(2, exported.RowsWritten);
        string text = File.ReadAllText(csv);
        Assert.Contains("Gdańsk", text);
        Assert.Contains("New", text);
        Assert.DoesNotContain("Remove", text);
        Assert.Contains("rowsWritten", AgentJson.Serialize(exported));
        await Assert.ThrowsAsync<AgentUsageException>(() => agent.EditAccessAsync(source, copy, json, preview.PreviewToken, default));
        string cli = files.PathFor("cli.accdb");
        var saved = await RunAsync("edit", source, "--changes", changes, "--output", cli);
        Assert.True(saved.ExitCode == 0, saved.Error);
        var duplicate = await RunAsync("edit", source, "--changes", changes, "--output", cli);
        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, duplicate.ExitCode);
        using var output = AccessDocument.Load(cli);
        Assert.Equal(2, output.Tables["Items"].RowCount);
    }

    [Fact]
    public async Task DuplicatePropertiesAndInvalidKeysCannotPublishAPartialCopy() {
        using var files = new WorkFiles();
        string input = files.PathFor("items.accdb"), copy = files.PathFor("edited.accdb");
        CreateInventory(input, (1, "Keep"));
        var agent = new OfficeImoAgentService(new AgentPathPolicy([files.DirectoryPath]));
        foreach (var json in new[] {
            """[{"table":"Items","operation":"delete","key":2,"key":1}]""",
            """[{"table":"Items","operation":"delete","key":1},{"table":"Items","operation":"delete","key":99}]""",
            """[{"table":"Items","operation":"delete","key":1,"cascade":true}]"""
        }) {
            await Assert.ThrowsAsync<AgentUsageException>(() => agent.EditAccessAsync(input, copy, json, null, default));
            Assert.False(File.Exists(copy));
        }
        var values = files.PathFor("attachments.accdb");
        File.Copy(Fixture("values-ace.accdb"), values);
        string folder = files.PathFor("extracted");
        var attachments = await agent.ExportAccessAsync(values, folder, "Structured", "Files", 100, default);
        Assert.True(attachments.AttachmentsWritten > 0);
        Assert.Equal(attachments.AttachmentsWritten, Directory.GetFiles(folder).Length);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task LocalStreamConversionsRespectSourceAndDestinationLocks(bool lockSource) {
        using var files = new WorkFiles();
        string source = files.PathFor("inventory.accdb"), target = files.PathFor("result.mdb");
        CreateInventory(source, (1, "Original"));
        var sidecar = files.PathFor(lockSource ? "inventory.laccdb" : "result.ldb");
        File.WriteAllText(sidecar, "open");
        var runner = new OfficeWorkflowRunner();
        Task<OfficeWorkflowResult> ConvertAsync() => runner.RunAsync(new() {
            Operation = OfficeWorkflowOperation.Convert, ConversionRouteId = "accdb-mdb",
            InputPath = source, OutputPath = target, FileConflict = OfficeFileConflictPolicy.Fail,
            InputStream = new("inventory.accdb", _ => Task.FromResult<Stream>(File.OpenRead(source)))
        });
        Assert.Equal(OfficeWorkflowStatus.Failed, (await ConvertAsync()).Status);
        Assert.False(File.Exists(target));
        File.Delete(sidecar);
        var completed = await ConvertAsync();
        Assert.True(completed.Status == OfficeWorkflowStatus.Completed, completed.Summary);
        using var database = AccessDocument.Load(target);
        Assert.Equal(1, database.Tables["Items"].RowCount);
    }

    [Theory]
    [InlineData("Amount", "1e-29")]
    [InlineData("Amount", "1.00000000000000000000000000000000001")]
    [InlineData("When", "\"2025-01-01T12:00:00.00000001\"")]
    public async Task TimestampOrDecimalRoundingCannotPassEditPreviewOrWrite(string field, string token) {
        using var files = new WorkFiles();
        string source = files.PathFor("prices.accdb"), copy = files.PathFor("copy.accdb");
        using (var document = AccessDocument.Create()) {
            var prices = document.Tables.Add("Prices");
            prices.Columns.Add("Id", AccessDataType.Int32);
            prices.Columns.Add("Amount", AccessDataType.Currency);
            prices.Columns.Add("When", AccessDataType.DateTime);
            prices.Indexes.AddPrimaryKey("PK_Prices", "Id");
            prices.AppendRow(new AccessRowValues { ["Id"] = 1, ["Amount"] = 12m });
            document.Save(source);
        }
        var agent = new OfficeImoAgentService(new AgentPathPolicy([files.DirectoryPath]));
        string json = $$$"""[{"table":"Prices","operation":"update","key":1,"values":{"{{{field}}}":{{{token}}}}}]""";
        string changes = files.PathFor("edits.json");
        await File.WriteAllTextAsync(changes, json);
        Assert.NotEqual(0, (await RunAsync("edit", source, "--changes", changes, "--output", copy)).ExitCode);
        Assert.False(File.Exists(copy));
        await Assert.ThrowsAsync<AgentUsageException>(() => agent.EditAccessAsync(source, copy, json, null, default));
        string valid = """[{"table":"Prices","operation":"update","key":1,"values":{"Amount":125e-2,"When":"2025-01-01T12:00:00"}}]""";
        var preview = await agent.EditAccessAsync(source, copy, valid, null, default);
        Assert.True((await agent.EditAccessAsync(source, copy, valid, preview.PreviewToken, default)).Result.Written);
        using var output = AccessDocument.Load(copy);
        using var rows = output.Tables["Prices"].OpenDataReader();
        Assert.True(rows.Read());
        Assert.Equal(1.25m, rows.GetDecimal(1));
        Assert.Equal(new DateTime(2025, 1, 1, 12, 0, 0), rows.GetDateTime(2));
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
