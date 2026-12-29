using OfficeIMO.Project;
using OfficeIMO.Reader.Project;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderProjectTests {
    [Fact]
    public void MpxWithPdfMentionKeepsProjectRoutingAndSplitsTaskRowsByTextBudget() {
        var input = new System.Text.StringBuilder("MPX,Fixture,4.0,ANSI\r\n0,See %PDF- in the export notes\r\n61,90,98,1,40\r\n");
        for (int i = 1; i <= 20; i++)
            input.Append($"70,{i},{i},Task {i} {new string('x', 80)},1d\r\n");
        using var stream = new MemoryStream(System.Text.Encoding.ASCII.GetBytes(input.ToString()));
        var options = new ReaderOptions { MaxChars = 512, DetectionMode = ReaderDetectionMode.PreferContent };
        var result = Reader().ReadDocument(stream, "plan.mpx", options);
        Assert.Equal(ReaderInputKind.Project, result.Kind);
        var tasks = result.Chunks.Where(c => c.Tables!.Any(t => t.Kind == "project-tasks")).ToArray();
        Assert.True(tasks.Length > 1);
        Assert.All(tasks, chunk => Assert.True(chunk.Text.Length <= options.MaxChars));
        Assert.Equal(20, tasks.Sum(c => c.Tables!.Single().Rows.Count));
    }

    private sealed class ForwardOnly : MemoryStream {
        internal ForwardOnly(byte[] input) : base(input, writable: false) { }
        public override bool CanSeek => false;
        internal long Consumed => base.Position;
    }

    [Theory]
    [InlineData(null, false, 64)]
    [InlineData(null, true, 16)]
    [InlineData("plan.mpp", true, 16)]
    public void ProjectStreamStopsBufferingAtItsLimit(string? name, bool safe, int mebibytes) {
        var input = new byte[(mebibytes + 1) * 1024 * 1024];
        File.ReadAllBytes(Fixture("delivery.mpp")).CopyTo(input, 0);
        using var stream = new ForwardOnly(input);
        ReaderOptions options = safe ? ReaderOptions.CreateSafeIngestion() : new ReaderOptions();
        options.DetectionMode = ReaderDetectionMode.PreferContent;
        options.DetectionMaxProbeBytes = 256 * 1024;

        Assert.ThrowsAny<IOException>(() => Reader().ReadDocument(stream, name, options));

        long limit = mebibytes * 1024L * 1024;
        Assert.InRange(stream.Consumed, limit, limit + 1);
    }

    [Fact]
    public void RaisedInputLimitAlsoAdmitsTheTextOfALargerMpxSchedule() {
        byte[] header = System.Text.Encoding.ASCII.GetBytes("MPX,Fixture,4.0,ANSI\r\n61,90,1\r\n70,1,Only task\r\n");
        byte[] input = Enumerable.Repeat((byte)' ', 65 * 1024 * 1024).ToArray();
        header.CopyTo(input, 0);
        input[input.Length - 1] = (byte)'\n';

        var chunks = Reader().ReadDocument(new MemoryStream(input), "plan.mpx", new ReaderOptions { MaxInputBytes = 128L * 1024 * 1024 }).Chunks;

        Assert.Contains(chunks, chunk => chunk.Text.Contains("Only task", StringComparison.Ordinal));
    }

    private static string Fixture(string file) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Project", file);
    private static OfficeDocumentReader Reader() => new OfficeDocumentReaderBuilder().AddProjectHandler().Build();

    [Fact]
    public void DesktopScheduleRetainsStoredHierarchyAndReferencesInBoundedChunks() {
        var reader = Reader();
        var path = Fixture("delivery.mpp");
        var options = new ReaderOptions { MaxTableRows = 2 };
        var result = reader.ReadDocument(path, options);
        Assert.Equal(ReaderInputKind.Project, result.Kind);
        var tables = result.Chunks.SelectMany(c => c.Tables!).ToArray();
        Assert.All(tables, t => Assert.InRange(t.Rows.Count, 1, 2));
        var tasks = tables.Where(t => t.Kind == "project-tasks").SelectMany(t => t.Rows).ToArray();
        Assert.Equal(new[] { "Delivery", "Design", "Build", "Release" }, tasks.Select(r => r[2]));
        Assert.Equal("1", tasks[2][1]);
        var resource = Assert.Single(tables.Single(t => t.Kind == "project-resources").Rows);
        Assert.Equal("Engineer", resource[1]);
        Assert.Contains(tables.Where(t => t.Kind == "project-assignments").SelectMany(t => t.Rows), row => row[2] == resource[0]);
        using var stream = File.OpenRead(path);
        var json = reader.ReadDocument(stream, "delivery.mpp", options).ToJson();
        var restored = OfficeDocumentReadResult.Parse(json);
        var previous = System.Text.Json.Nodes.JsonNode.Parse(json)!.AsObject();
        previous["schemaVersion"] = 19;
        Assert.Throws<System.Text.Json.JsonException>(() => OfficeDocumentReadResult.Parse(previous.ToJsonString()));
        Assert.True(stream.CanRead);
        Assert.Contains(restored.Metadata, m => m.Name == "Format" && m.Value == "Mpp14");
        Assert.Contains(restored.Metadata, m => m.Name == "ProducerVersion" && m.Value == "16,0,20326,20144");
        Assert.Contains(restored.Metadata, m => m.Name == "EditProfile" && m.Value == "PreserveSource");
        Assert.Equal(result.Chunks.Select(c => c.Text), restored.Chunks.Select(c => c.Text));
        Assert.All(restored.Chunks, c => Assert.Equal(ReaderInputKind.Project, c.Kind));
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp8, "test.mpp")]
    [InlineData(ProjectFileFormat.Mpp9, "test.mpp")]
    [InlineData(ProjectFileFormat.Mpp12, "test.mpp")]
    [InlineData(ProjectFileFormat.Mpt14, "test.mpt")]
    [InlineData(ProjectFileFormat.Mpx4, "test.mpx")]
    public void ExtractsSupportedGenerationsAndIdentifiesRenamedCompoundFiles(ProjectFileFormat format, string name) {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Tasks.Add("Inventory").Duration = ProjectDuration.WorkingDays(1);
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        byte[] bytes = output.ToArray();
        var reader = Reader();
        if (format != ProjectFileFormat.Mpx4) {
            var detection = reader.Detect(bytes, "unknown.bin", new ReaderDetectionOptions {
                Mode = ReaderDetectionMode.PreferContent, InspectContainers = true
            });
            Assert.Equal(ReaderInputKind.Project, detection.ContentKind);
        }
        var result = reader.ReadDocument(bytes, name);
        Assert.Contains(result.Chunks, c => c.Text.Contains("Inventory"));
    }

    [Fact]
    public void RejectsProtectedFilesAndCancellationBeforeExtraction() {
        var reader = Reader();
        Assert.Throws<NotSupportedException>(() => reader.ReadDocument(Fixture("read-protected.mpp")));
        Assert.Throws<NotSupportedException>(() => reader.ReadDocument(File.ReadAllBytes(Fixture("delivery.mpp")), @"templates\Global.mpt"));
        Assert.ThrowsAny<OperationCanceledException>(() =>
            reader.ReadDocument(Fixture("delivery.mpp"), cancellationToken: new CancellationToken(true)));
    }
}
