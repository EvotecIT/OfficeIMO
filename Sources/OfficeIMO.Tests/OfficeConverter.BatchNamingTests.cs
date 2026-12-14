using System.Reflection;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeConverterBatchNamingTests {
    [Theory]
    [InlineData("Sales.docx", "Sales.pdf")]
    [InlineData("Sales.v2.DOCX", "Sales.v2.pdf")]
    public async Task WordToPdfPlanAndConversionReplaceOnlyTheFinalExtension(string name, string expectedName) {
        using var files = new NamingFiles();
        string source = files.PathInInput(name);
        using (var word = WordDocument.Create()) { word.AddParagraph("Sales document content"); word.Save(source); }
        byte[] sourceBytes = File.ReadAllBytes(source);
        OfficeBatchOptions settings = files.Settings(source);
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings);
        string expected = Path.Combine(files.Output, expectedName);
        Assert.True(plan.CanRun);
        Assert.Equal(expected, Assert.Single(plan.Items).OutputPath);
        Assert.False(Directory.Exists(files.Output));
        OfficeBatchReport result = await OfficeConverter.ConvertBatchAsync(settings);
        Assert.True(result.Succeeded, Describe(result));
        OfficeBatchItemReport item = Assert.Single(result.Items);
        Assert.Equal(expected, item.OutputPath);
        Assert.Equal(expected, Assert.IsType<OfficeConversionReport>(item.Report).OutputPath);
        OfficeBatchReport restored = OfficeBatchReport.Parse(result.ToJson());
        Assert.Equal(expected, Assert.Single(restored.Items).OutputPath);
        using var pdf = PdfDocument.Load(expected);
        Assert.Contains("Sales document content", pdf.ExtractText());
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
    }

    [Fact]
    public async Task DirectoryBatchRetainsRelativeFoldersWithTheSameStem() {
        using var files = new NamingFiles();
        files.Write("North/Sales.txt", "North sales");
        files.Write("South/Sales.txt", "South sales");
        var settings = new OfficeBatchOptions { InputDirectory = files.Input, OutputDirectory = files.Output };
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings);
        Assert.True(plan.CanRun); Assert.Equal(0, plan.Collisions);
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(OfficeBatchOptions.ForDirectory(files.Input, files.Output, OfficeDocumentFormat.Pdf));
        Assert.True(report.Succeeded, Describe(report)); Assert.Equal(2, report.Summary.Completed);
        foreach (string region in new[] { "North", "South" }) {
            string expected = Path.Combine(files.Output, region, "Sales.pdf");
            Assert.Contains(plan.Items, item => item.OutputPath == expected);
            Assert.Contains(report.Items, item => item.OutputPath == expected);
            using var pdf = PdfDocument.Load(expected);
            Assert.Contains(region + " sales", pdf.ExtractText());
        }
    }

    [Theory]
    [InlineData(OfficeFileConflictPolicy.Fail)]
    [InlineData(OfficeFileConflictPolicy.Rename)]
    [InlineData(OfficeFileConflictPolicy.Replace)]
    public async Task InputsThatShareAnOutputNameAreRefusedBeforeAnyWriteUnlessRenamed(OfficeFileConflictPolicy policy) {
        using var files = new NamingFiles();
        string first = files.Write("North/Sales.txt", "First sales");
        string second = files.Write("South/Sales.md", "Second sales");
        string third = files.Write("North/Costs.txt", "Costs");
        OfficeBatchOptions settings = files.Settings(first, second, third) with { FileConflict = policy };
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings);
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(settings);
        Assert.Equal(1, plan.Collisions);
        Assert.Equal(plan.CanRun, report.Succeeded);
        if (policy == OfficeFileConflictPolicy.Rename) {
            Assert.True(report.Succeeded, Describe(report));
            Assert.Equal(new[] { "Sales.pdf", "Sales (1).pdf", "Costs.pdf" }, plan.Items.Select(item => Path.GetFileName(item.OutputPath)));
            Assert.Equal(plan.Items.Select(item => (item.InputPath, item.OutputPath)).OrderBy(item => item),
                report.Items.Select(item => (item.InputPath, item.OutputPath)).OrderBy(item => item));
            using var pdf = PdfDocument.Load(Path.Combine(files.Output, "Sales (1).pdf")); Assert.Contains("Second sales", pdf.ExtractText());
            return;
        }
        string message = Assert.Single(plan.Items, item => item.Disposition == "Blocked").Message;
        Assert.Contains(first, message); Assert.Contains(second, message);
        Assert.Contains(message, report.Summary.FailureSummary);
        Assert.Equal(0, report.Summary.Completed);
        Assert.False(Directory.Exists(files.Output));
    }

    [Fact]
    public async Task RenamedBatchCanRunAgainWithoutConvertingFinishedFiles() {
        using var files = new NamingFiles();
        OfficeBatchOptions settings = files.Settings(files.Write("North/Sales.txt", "North"), files.Write("South/Sales.txt", "South")) with {
            FileConflict = OfficeFileConflictPolicy.Rename, SkipExistingOutputs = true
        };
        Assert.Equal(2, (await OfficeConverter.ConvertBatchAsync(settings)).Summary.Completed);
        Assert.Equal(2, (await OfficeConverter.ConvertBatchAsync(settings)).Summary.Skipped);
        Assert.Equal(2, Directory.GetFiles(files.Output).Length);
    }

    [Theory]
    [InlineData(OfficeFileConflictPolicy.Fail)]
    [InlineData(OfficeFileConflictPolicy.Rename)]
    [InlineData(OfficeFileConflictPolicy.Replace)]
    public async Task ExistingDestinationIsCheckedAtTheReplacedName(OfficeFileConflictPolicy policy) {
        using var files = new NamingFiles();
        string source = files.Write("Sales.txt", "New sales");
        Directory.CreateDirectory(files.Output);
        string expected = Path.Combine(files.Output, "Sales.pdf");
        byte[] original = Encoding.UTF8.GetBytes("Keep existing destination"); File.WriteAllBytes(expected, original);
        OfficeBatchOptions settings = files.Settings(source) with { FileConflict = policy };
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings);
        Assert.Equal(1, plan.Collisions); Assert.Equal(policy != OfficeFileConflictPolicy.Fail, plan.CanRun);
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(settings);
        Assert.Equal(policy != OfficeFileConflictPolicy.Fail, report.Succeeded);
        if (policy != OfficeFileConflictPolicy.Replace) Assert.Equal(original, File.ReadAllBytes(expected));
        if (policy != OfficeFileConflictPolicy.Fail) {
            string output = Assert.Single(report.Items).OutputPath!;
            Assert.Equal(policy == OfficeFileConflictPolicy.Rename ? Path.Combine(files.Output, "Sales (1).pdf") : expected, output);
            using var pdf = PdfDocument.Load(output); Assert.Contains("New sales", pdf.ExtractText());
        }
    }

    [Fact]
    public async Task ParallelRenamePublishesDistinctArtifactsForFlattenedInputs() {
        using var files = new NamingFiles();
        string first = files.Write("North/Sales.txt", "North concurrent content");
        string second = files.Write("South/Sales.txt", "South concurrent content");
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(files.Settings(first, second) with {
            MaxParallelism = 2, FileConflict = OfficeFileConflictPolicy.Rename
        });
        Assert.True(report.Succeeded, Describe(report)); Assert.Equal(2, report.Summary.Completed);
        Assert.Equal(new[] { "Sales (1).pdf", "Sales.pdf" }, report.Items.Select(item => Path.GetFileName(item.OutputPath)).OrderBy(name => name, StringComparer.Ordinal));
        foreach (OfficeBatchItemReport item in report.Items) {
            using var pdf = PdfDocument.Load(item.OutputPath!);
            Assert.Contains(File.ReadAllText(item.InputPath), pdf.ExtractText());
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task DurableSelectionCannotShareACompletionArtifactAcrossDistinctInputs(int parallelism) {
        using var files = new NamingFiles();
        // Identical bytes do not turn two distinct selected inputs into one durable destination owner.
        string first = files.Write("North/Sales.txt", "Identical sales content");
        string second = files.Write("South/Sales.txt", "Identical sales content");
        OfficeBatchOptions settings = files.Settings(first, second) with {
            MaxParallelism = parallelism, ResumeFrom = Path.Combine(files.Output, "batch.json")
        };
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings);
        Assert.False(plan.CanRun); Assert.Equal(1, plan.Collisions); Assert.Equal(1, plan.Failed);
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(settings);
        Assert.False(report.Succeeded); Assert.Equal(0, report.Summary.Completed); Assert.Equal(1, report.Summary.Failed);
        Assert.False(Directory.Exists(files.Output));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DuplicatePlanDestinationsStayBlockedWhenPublicationCreatesTheirParent(bool createOutput) {
        using var files = new NamingFiles();
        string first = files.Write("North/Sales.txt", "First source");
        string second = files.Write("South/Sales.txt", "Second source");
        string output = Path.Combine(files.Output, "Sales.pdf");
        var settings = files.Settings(first, second) with { ResumeFrom = Path.Combine(files.Output, "batch.json") };
        Assert.False(Directory.Exists(files.Output));
        var progress = new CreatePublicationEntries(files.Output, output, createOutput);
        OfficeBatchPlan plan = await OfficeConverter.PlanAsync(settings, progress);
        Assert.False(plan.CanRun);
        Assert.Equal(2, plan.Selected);
        Assert.Equal(1, plan.Collisions);
        Assert.Equal(1, plan.Failed);
        Assert.Equal(new[] { "Selected", "Blocked" }, plan.Items.Select(item => item.Disposition));
        Assert.False(File.Exists(settings.ResumeFrom));
        Assert.False(Directory.Exists(settings.ResumeFrom + ".state"));
    }

    private sealed class CreatePublicationEntries(string directory, string output, bool createOutput) : IProgress<OfficeBatchPlanItem> {
        private bool _created;
        public void Report(OfficeBatchPlanItem item) {
            if (_created) return;
            _created = true;
            Directory.CreateDirectory(directory);
            if (createOutput) File.WriteAllText(output, "Published while the remaining files were being planned");
        }
    }

    [Fact]
    public async Task CheckpointNamesItsOwnSchema() {
        using var files = new NamingFiles(); string source = files.Write("Sales.txt", "Text");
        OfficeBatchOptions settings = files.Settings(source) with { ResumeFrom = Path.Combine(files.Output, "batch.json") };
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(settings);
        Assert.Equal("officeimo.conversion.batch.v2", report.Schema);
        foreach (string state in Directory.GetFiles(settings.ResumeFrom + ".state", "*.json", SearchOption.AllDirectories).Append(settings.ResumeFrom!)) {
            using JsonDocument json = JsonDocument.Parse(File.ReadAllBytes(state));
            Assert.Contains(json.RootElement.EnumerateObject(), value => value.Name.Equals("schema", StringComparison.OrdinalIgnoreCase)
                && value.Value.GetString() == "officeimo.conversion.checkpoint.v1");
        }
    }

    [Fact]
    public async Task AppendStyleCheckpointPlanIsRejectedWithoutMovingOrReplacingArtifacts() {
        using var files = new NamingFiles(); string source = files.Write("Sales.txt", "Legacy source");
        Directory.CreateDirectory(files.Output);
        OfficeBatchOptions settings = files.Settings(source) with { ResumeFrom = Path.Combine(files.Output, "batch.json") };
        // Reconstruct the previously persisted v2 append-style plan, including its physical identity keys.
        // Reflection reads the existing internal identity implementation; no product test hook is introduced.
        MethodInfo identity = typeof(OfficeColor).Assembly.GetType("OfficeIMO.Internal.OfficePathIdentity", throwOnError: true)!
            .GetMethod("GetPathIdentityKey", BindingFlags.Static | BindingFlags.NonPublic)!;
        string outputIdentity = (string)identity.Invoke(null, [files.Output])!;
        string oldHash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(string.Join("\n",
            "officeimo.conversion.batch.v2", "selected-files", outputIdentity, ".pdf"))));
        byte[] plan = JsonSerializer.SerializeToUtf8Bytes(new { Schema = "officeimo.conversion.batch.v2", ConfigurationSha256 = oldHash });
        File.WriteAllBytes(settings.ResumeFrom!, plan);
        string legacyOutput = Path.Combine(files.Output, "Sales.txt.pdf"); File.WriteAllText(legacyOutput, "Retain legacy artifact");
        InvalidDataException rejected = await Assert.ThrowsAsync<InvalidDataException>(() => OfficeConverter.ConvertBatchAsync(settings));
        Assert.Contains("new job destination and checkpoint", rejected.Message);
        Assert.Equal(plan, File.ReadAllBytes(settings.ResumeFrom!)); Assert.Equal("Retain legacy artifact", File.ReadAllText(legacyOutput));
        Assert.False(File.Exists(Path.Combine(files.Output, "Sales.pdf")));
        Assert.Empty(Directory.GetFiles(settings.ResumeFrom + ".state", "*.json", SearchOption.AllDirectories));
    }

    private static string Describe(OfficeBatchReport report) => string.Join("; ", report.Items.Select(item => item.Summary));

    private sealed class NamingFiles : IDisposable {
        internal string Root { get; } = Directory.CreateTempSubdirectory("officeimo-batch-naming-").FullName;
        internal string Input => Path.Combine(Root, "input");
        internal string Output => Path.Combine(Root, "output");
        internal string PathInInput(string relative) {
            string path = Path.Combine(Input, relative.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(path)!); return path;
        }
        internal string Write(string relative, string text) { string path = PathInInput(relative); File.WriteAllText(path, text); return path; }
        internal OfficeBatchOptions Settings(params string[] sources) => new() { InputPaths = sources, OutputDirectory = Output };
        public void Dispose() => Directory.Delete(Root, recursive: true);
    }
}
