using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class OfficeWorkflowPublicationGuardTests {
    [Theory]
    [InlineData("convert", OfficeFileConflictPolicy.Replace)]
    [InlineData("assembly", OfficeFileConflictPolicy.Replace)]
    [InlineData("images", OfficeFileConflictPolicy.Replace)]
    [InlineData("convert", OfficeFileConflictPolicy.Fail)]
    [InlineData("assembly", OfficeFileConflictPolicy.Fail)]
    [InlineData("images", OfficeFileConflictPolicy.Fail)]
    public async Task DeniedPublicationPreservesExistingOutputAndCleansStaging(string operation, OfficeFileConflictPolicy policy) {
        using var scope = new Scope();
        string target = Path.Combine(scope.Root, operation == "images" ? "output" : "output.pdf");
        string sentinel = operation == "images" ? Path.Combine(Directory.CreateDirectory(target).FullName, "previous.txt") : target;
        File.WriteAllText(sentinel, "previous output");
        var guard = new Guard((path, directory, token) => {
            Assert.Equal(target, path);
            Assert.Equal(operation == "images", directory);
            return ValueTask.FromResult(false);
        });

        var result = await RunAsync(scope, operation, target, policy, guard);

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Null(result.Path);
        Assert.Equal("previous output", File.ReadAllText(sentinel));
        Assert.Equal(1, guard.Calls);
        Assert.DoesNotContain(Directory.EnumerateFileSystemEntries(scope.Root), path => Path.GetFileName(path).StartsWith('.'));
        Assert.DoesNotContain(Directory.EnumerateFileSystemEntries(scope.Root), path => path.Contains("officeimo-recovery-"));
    }

    [Fact]
    public async Task OutputNameAtTheFileNameLimitPublishes() {
        using var scope = new Scope();
        string source = Path.Combine(scope.Root, "source.pdf");
        File.WriteAllBytes(source, PdfDocument.Create(document => document.Page(_ => { })).ToBytes());
        string output = Path.Combine(scope.Root, new string('a', 251) + ".pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new() {
            Operation = OfficeWorkflowOperation.Optimize, InputPath = source, OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(output, result.OutputPath);
        Assert.True(File.Exists(output));
    }

    [Theory]
    [InlineData(OfficeWorkflowOperation.Optimize)]
    [InlineData(OfficeWorkflowOperation.Sanitize)]
    public async Task ReplaceCannotOverwriteALocalSourceWithItsOwnResult(OfficeWorkflowOperation operation) {
        using var scope = new Scope();
        string source = Path.Combine(scope.Root, "source.pdf");
        byte[] original = PdfDocument.Create(document => document.Page(_ => { })).ToBytes();
        File.WriteAllBytes(source, original);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new() {
            Operation = operation, InputPath = source, OutputPath = source, FileConflict = OfficeFileConflictPolicy.Replace
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Null(result.OutputPath);
        Assert.Equal(original, File.ReadAllBytes(source));
    }

    [Theory]
    [InlineData("convert")]
    [InlineData("assembly")]
    [InlineData("images")]
    public async Task RenameChecksActualCandidateEvenWhenOwnedPathDoesNotExist(string operation) {
        using var scope = new Scope();
        string target = Path.Combine(scope.Root, operation == "images" ? "output" : "output.pdf");
        var guard = new Guard((path, _, _) => ValueTask.FromResult(path != target));
        var result = await RunAsync(scope, operation, target, OfficeFileConflictPolicy.Rename, guard);
        Assert.Equal(OfficeWorkflowStatus.Completed, result.Status);
        Assert.Equal(operation == "images" ? Path.Combine(scope.Root, "output (1)") : Path.Combine(scope.Root, "output (1).pdf"), result.Path);
        Assert.False(File.Exists(target));
        Assert.False(Directory.Exists(target));
        Assert.Equal(2, guard.Calls);
        if (operation != "images") {
            var pdf = PdfDocument.Load(new System.IO.MemoryStream(File.ReadAllBytes(result.Path!)));
            Assert.True(pdf.Inspect().PageCount > 0);
        } else {
            Assert.NotEmpty(Directory.GetFiles(result.Path!, "*.svg"));
        }
    }

    [Theory]
    [InlineData("convert", false)]
    [InlineData("convert", true)]
    [InlineData("assembly", false)]
    [InlineData("assembly", true)]
    [InlineData("images", false)]
    [InlineData("images", true)]
    public async Task CancellationOrGuardFailureCannotPublish(string operation, bool throws) {
        using var scope = new Scope();
        using var cancellation = new CancellationTokenSource();
        string target = Path.Combine(scope.Root, operation == "images" ? "output" : "output.pdf");
        var guard = new Guard(async (_, _, _) => {
            await Task.Yield();
            if (throws) throw new IOException("Ownership unavailable");
            cancellation.Cancel();
            return true;
        });
        var result = await RunAsync(scope, operation, target, OfficeFileConflictPolicy.Rename, guard, cancellation.Token);
        Assert.Equal(throws ? OfficeWorkflowStatus.Failed : OfficeWorkflowStatus.Cancelled, result.Status);
        Assert.False(File.Exists(target));
        Assert.False(Directory.Exists(target));
        Assert.Null(result.Path);
    }

    private static async Task<(OfficeWorkflowStatus Status, string? Path)> RunAsync(Scope scope, string operation,
        string target, OfficeFileConflictPolicy policy, IOfficePublicationGuard guard, CancellationToken token = default) {
        var runner = new OfficeWorkflowRunner();
        if (operation == "assembly") {
            var result = await runner.AssemblePdfAsync(new PdfAssemblyRequest {
                Sources = [scope.Pdf], OutputPath = target, FileConflict = policy, PublicationGuard = guard
            }, cancellationToken: token);
            return (result.Status, result.OutputPath);
        }
        if (operation == "images") {
            var result = await runner.ExportPdfPagesAsync(new PdfPageImageExportRequest {
                InputPath = scope.Pdf, OutputDirectory = target, Format = OfficeImageExportFormat.Svg,
                FileConflict = policy, PublicationGuard = guard
            }, cancellationToken: token);
            return (result.Status, result.OutputDirectory);
        }
        var conversion = await runner.RunAsync(new OfficeWorkflowRequest {
            InputPath = scope.Html, OutputPath = target, ConversionRouteId = "html-pdf",
            FileConflict = policy, PublicationGuard = guard
        }, cancellationToken: token);
        return (conversion.Status, conversion.OutputPath);
    }

    private sealed class Guard(Func<string, bool, CancellationToken, ValueTask<bool>> check) : IOfficePublicationGuard {
        public int Calls { get; private set; }
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken cancellationToken) {
            Calls++;
            return check(path, isDirectory, cancellationToken).AsTask();
        }
    }

    private sealed class Scope : IDisposable {
        public string Root { get; } = Path.Combine(Path.GetTempPath(), "officeimo-publication-" + Guid.NewGuid().ToString("N"));
        public string Pdf => Path.Combine(Root, "source.pdf");
        public string Html => Path.Combine(Root, "source.html");
        public Scope() {
            Directory.CreateDirectory(Root);
            File.WriteAllText(Html, "<html><body><p>Publication acceptance</p></body></html>");
            PdfDocument.Create(document => document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(300)))).Save(Pdf);
        }
        public void Dispose() => Directory.Delete(Root, recursive: true);
    }
}
