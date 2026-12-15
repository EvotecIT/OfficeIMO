using System.IO.Compression;
using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public async Task Conversions_apply_the_loss_policy_file_conflict_and_output_limit() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            using IWorkSourceDocument source = IWorkSourceDocument.Load(CorpusFixture("picodocs/sample-v14.4.pages"), IWorkDocumentKind.Pages);
            var partial = new IWorkConversionOptions { KeepPartialEditableContent = true };
            string destination = Path.Combine(directory, "report.docx");
            Assert.True(source.SaveAsWord(destination, partial).HasLoss);
            byte[] written = File.ReadAllBytes(destination);

            var keep = partial.Clone();
            keep.FileConflict = OfficeFileConflictPolicy.Fail;
            Assert.Contains("already exists", Assert.Throws<OfficeConversionException>(() => source.SaveAsWord(destination, keep)).ToString());
            await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsWordAsync(destination, keep));
            var rename = partial.Clone();
            rename.FileConflict = OfficeFileConflictPolicy.Rename;
            Assert.Equal(Path.Combine(directory, "report-2.docx"), source.SaveAsWord(destination, rename).OutputPath);
            Assert.Equal(Path.Combine(directory, "report-3.docx"), (await source.SaveAsWordAsync(destination, rename)).OutputPath);
            Assert.True(File.Exists(Path.Combine(directory, "report-3.docx")));
            var small = partial.Clone();
            small.MaxOutputBytes = 100;
            Assert.Throws<OfficeConversionException>(() => source.SaveAsWord(destination, small));
            var strict = partial.Clone();
            strict.LossPolicy = OfficeLossPolicy.Fail;
            Assert.Throws<OfficeConversionException>(() => source.ConvertToWord(strict));
            Assert.Throws<OfficeConversionException>(() => source.SaveAsWord(destination, strict));

            Assert.Equal(written, File.ReadAllBytes(destination));
            Assert.Equal(3, Directory.GetFiles(directory).Length);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, "nim-iwork/simple.pages")]
    [InlineData(IWorkDocumentKind.Numbers, "nim-iwork/simple.numbers")]
    [InlineData(IWorkDocumentKind.Keynote, "nim-iwork/simple.key")]
    public async Task Adapter_path_saves_keep_the_original_package(IWorkDocumentKind kind, string fixture) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-iwork-source-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, Path.GetFileName(fixture));
        byte[] expected = File.ReadAllBytes(Fixture(fixture));
        try {
            File.WriteAllBytes(path, expected);
            using var source = IWorkSourceDocument.Load(path, kind);
            string inputAlias = Path.Combine(directory, ".", Path.GetFileName(path));
            ArgumentException synchronous = Assert.Throws<ArgumentException>(() => {
                _ = kind switch {
                    IWorkDocumentKind.Pages => source.SaveAsWord(inputAlias),
                    IWorkDocumentKind.Numbers => source.SaveAsExcel(inputAlias),
                    _ => source.SaveAsPowerPoint(inputAlias)
                };
            });
            Assert.Equal("path", synchronous.ParamName);
            ArgumentException asynchronous = await Assert.ThrowsAsync<ArgumentException>(() => kind switch {
                IWorkDocumentKind.Pages => source.SaveAsWordAsync(path),
                IWorkDocumentKind.Numbers => source.SaveAsExcelAsync(path),
                _ => source.SaveAsPowerPointAsync(path)
            });
            Assert.Equal("path", asynchronous.ParamName);
            Assert.Equal(expected, File.ReadAllBytes(path));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, "nim-iwork/simple.pages", ".dotx", ".pdf")]
    [InlineData(IWorkDocumentKind.Numbers, "nim-iwork/simple.numbers", ".xltx", ".xlt")]
    [InlineData(IWorkDocumentKind.Keynote, "nim-iwork/simple.key", ".potx", ".ppa")]
    public async Task Adapter_path_saves_write_the_type_of_their_extension(IWorkDocumentKind kind, string fixture, string template, string refused) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-iwork-type-" + Guid.NewGuid().ToString("N"));
        try {
            using var source = IWorkSourceDocument.Load(Fixture(fixture), kind);
            OfficeConversionReport Save(string path) => kind switch {
                IWorkDocumentKind.Pages => source.SaveAsWord(path),
                IWorkDocumentKind.Numbers => source.SaveAsExcel(path),
                _ => source.SaveAsPowerPoint(path)
            };
            Task<OfficeConversionReport> SaveAsync(string path) => kind switch {
                IWorkDocumentKind.Pages => source.SaveAsWordAsync(path),
                IWorkDocumentKind.Numbers => source.SaveAsExcelAsync(path),
                _ => source.SaveAsPowerPointAsync(path)
            };
            Assert.Throws<NotSupportedException>(() => Save(Path.Combine(directory, "refused" + refused)));
            await Assert.ThrowsAsync<NotSupportedException>(() => SaveAsync(Path.Combine(directory, "refused" + refused)));
            Assert.False(Directory.Exists(directory));

            Directory.CreateDirectory(directory);
            string synchronous = Path.Combine(directory, "sync" + template), asynchronous = Path.Combine(directory, "async" + template);
            Save(synchronous);
            await SaveAsync(asynchronous);
            foreach (string path in new[] { synchronous, asynchronous }) {
                using ZipArchive package = ZipFile.OpenRead(path);
                using var types = new StreamReader(package.GetEntry("[Content_Types].xml")!.Open());
                Assert.Contains("ml.template.main+xml", types.ReadToEnd(), StringComparison.Ordinal);
            }
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void Adapter_path_save_cannot_add_output_inside_the_source_bundle() {
        string bundle = Path.Combine(Path.GetTempPath(), "officeimo-iwork-source-" + Guid.NewGuid().ToString("N") + ".pages");
        string moved = bundle + ".moved";
        string relocatedMember = bundle + ".member";
        try {
            ZipFile.ExtractToDirectory(Fixture("nim-iwork/simple.pages"), bundle);
            using var source = IWorkSourceDocument.Load(bundle);
            string destination = Path.Combine(bundle, "new", "converted.docx");

            Assert.Throws<ArgumentException>(() => source.SaveAsWord(destination));
            Assert.False(Directory.Exists(Path.GetDirectoryName(destination)));

            Directory.Move(bundle, moved);
            string movedDestination = Path.Combine(moved, "converted.docx");
            Assert.Throws<ArgumentException>(() => source.SaveAsWord(movedDestination));
            Assert.False(File.Exists(movedDestination));

            string member = Directory.EnumerateFiles(moved, "*", SearchOption.AllDirectories).First();
            byte[] memberBytes = File.ReadAllBytes(member);
            File.Move(member, relocatedMember);
            Assert.Throws<ArgumentException>(() => source.SaveAsWord(relocatedMember));
            Assert.Equal(memberBytes, File.ReadAllBytes(relocatedMember));
        } finally {
            if (Directory.Exists(bundle)) Directory.Delete(bundle, recursive: true);
            if (Directory.Exists(moved)) Directory.Delete(moved, recursive: true);
            File.Delete(relocatedMember);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Adapter_path_save_recognizes_the_original_file_after_it_is_renamed(bool openThroughFileStream) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-iwork-source-" + Guid.NewGuid().ToString("N") + ".pages");
        string moved = path + ".moved";
        byte[] expected = File.ReadAllBytes(Fixture("nim-iwork/simple.pages"));
        try {
            File.WriteAllBytes(path, expected);
            IWorkSourceDocument source;
            if (openThroughFileStream) {
                using FileStream stream = File.OpenRead(path);
                source = IWorkSourceDocument.Load(stream, IWorkDocumentKind.Pages);
            } else {
                source = IWorkSourceDocument.Load(path);
            }
            using (source) {
                File.Move(path, moved);
                Assert.Throws<ArgumentException>(() => source.SaveAsWord(moved));
                Assert.Equal(expected, File.ReadAllBytes(moved));
            }
        } finally {
            File.Delete(path);
            File.Delete(moved);
        }
    }

    [Fact]
    public async Task Adapter_path_save_can_replace_a_separate_destination() {
        string destination = Path.Combine(Path.GetTempPath(), "officeimo-iwork-output-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            using var source = IWorkSourceDocument.Load(Fixture("nim-iwork/simple.pages"));
            File.WriteAllText(destination, "previous output");

            OfficeConversionReport report = await source.SaveAsWordAsync(destination);

            Assert.Equal(Path.GetFullPath(destination), report.OutputPath);
            using var saved = OfficeIMO.Word.WordDocument.Load(destination);
            Assert.Contains(saved.Paragraphs, paragraph => paragraph.Text == "hello pages");
        } finally {
            File.Delete(destination);
        }
    }

    [Fact]
    public void Synchronous_adapter_stream_save_observes_cancellation_during_output() {
        using var source = IWorkSourceDocument.Load(Fixture("nim-iwork/simple.pages"));
        using var operation = new CancellationTokenSource();
        using var stream = new CancellingConversionStream(operation);

        Assert.Throws<OperationCanceledException>(() => source.SaveAsWord(stream, cancellationToken: operation.Token));
        Assert.True(stream.CanWrite);
        Assert.NotEqual(0, stream.Length);
    }

    private sealed class CancellingConversionStream(CancellationTokenSource operation) : MemoryStream {
        // Saves to a stream that can seek finish once they start.
        public override bool CanSeek => false;
        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count);
            operation.Cancel();
        }
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, "pages")]
    [InlineData(IWorkDocumentKind.Numbers, "numbers")]
    [InlineData(IWorkDocumentKind.Keynote, "key")]
    public void Value_only_entrypoints_reject_partial_editable_output_even_when_explicitly_enabled(
        IWorkDocumentKind kind, string extension) {
        using var package = ParagraphLayoutPackage(kind, BytesField(13, FloatField(2, float.NaN)));
        var options = new IWorkConversionOptions {
            Mode = IWorkConversionMode.EditableOnly, KeepPartialEditableContent = true
        };
        IWorkSourceDocument source = IWorkSourceDocument.Load(package, kind);
        Assert.Throws<InvalidOperationException>(() => ConvertValue(source, options));
        package.Position = 0;
        Assert.Throws<InvalidOperationException>(() => ConvertValue(package, kind, options));
        package.Position = 0;
        Assert.Throws<InvalidOperationException>(() => ConvertValue(package, kind, options, CancellationToken.None));
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + "." + extension);
        try {
            File.WriteAllBytes(path, package.ToArray());
            Assert.Throws<InvalidOperationException>(() => ConvertValue(path, kind, options));
            Assert.Throws<InvalidOperationException>(() => ConvertValue(path, kind, options, CancellationToken.None));
        } finally { File.Delete(path); }
        package.Position = 0;
        Assert.True(ConvertUnitReport(package, kind, visual: false).IsPartialEditableReconstruction);
    }

    [Theory]
    [InlineData("nim-iwork/simple.pages", IWorkDocumentKind.Pages)]
    [InlineData("nim-iwork/simple.numbers", IWorkDocumentKind.Numbers)]
    [InlineData("nim-iwork/simple.key", IWorkDocumentKind.Keynote)]
    public void Visual_previews_require_explicit_opt_in_and_value_only_entrypoints_still_reject_them(
        string fixture, IWorkDocumentKind kind) {
        IWorkSourceDocument source = IWorkSourceDocument.Load(CorpusFixture(fixture));
        var strict = new IWorkConversionOptions { Mode = IWorkConversionMode.VisualOnly };
        Assert.Throws<InvalidDataException>(() => ConvertValue(source, strict));
        var preview = new IWorkConversionOptions {
            Mode = IWorkConversionMode.VisualOnly, RequireCompleteVisualCoverage = false
        };
        Assert.Throws<InvalidOperationException>(() => ConvertValue(source, preview));
        IWorkConversionReport report;
        if (kind == IWorkDocumentKind.Pages) {
            using var result = source.ConvertToWord(preview); report = result.Report;
        } else if (kind == IWorkDocumentKind.Numbers) {
            using var result = source.ConvertToExcel(preview); report = result.Report;
        } else {
            using var result = source.ConvertToPowerPoint(preview); report = result.Report;
        }
        Assert.Equal(IWorkProjectionKind.VisualFallback, report.ProjectionKind);
        Assert.False(report.HasCompleteVisualCoverage);
        Assert.Contains(report.Diagnostics, d => d.Code == "IWORK_VISUAL_FALLBACK"
            && d.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission);
    }

    private static void ConvertValue(IWorkSourceDocument source, IWorkConversionOptions options) {
        using IDisposable value = source.Kind switch {
            IWorkDocumentKind.Pages => source.ConvertToWord(options).RequireCompleteEditableReconstruction(),
            IWorkDocumentKind.Numbers => source.ConvertToExcel(options).RequireCompleteEditableReconstruction(),
            _ => source.ConvertToPowerPoint(options).RequireCompleteEditableReconstruction()
        };
    }

    private static void ConvertValue(Stream stream, IWorkDocumentKind kind, IWorkConversionOptions options) {
        using IDisposable value = kind switch {
            IWorkDocumentKind.Pages => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Pages).ConvertToWord(options).RequireCompleteEditableReconstruction(),
            IWorkDocumentKind.Numbers => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Numbers).ConvertToExcel(options).RequireCompleteEditableReconstruction(),
            _ => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Keynote).ConvertToPowerPoint(options).RequireCompleteEditableReconstruction()
        };
    }

    private static void ConvertValue(string path, IWorkDocumentKind kind, IWorkConversionOptions options) {
        using IDisposable value = kind switch {
            IWorkDocumentKind.Pages => IWorkSourceDocument.Load(path, IWorkDocumentKind.Pages).ConvertToWord(options).RequireCompleteEditableReconstruction(),
            IWorkDocumentKind.Numbers => IWorkSourceDocument.Load(path, IWorkDocumentKind.Numbers).ConvertToExcel(options).RequireCompleteEditableReconstruction(),
            _ => IWorkSourceDocument.Load(path, IWorkDocumentKind.Keynote).ConvertToPowerPoint(options).RequireCompleteEditableReconstruction()
        };
    }

    private static void ConvertValue(Stream stream, IWorkDocumentKind kind, IWorkConversionOptions options, CancellationToken token) {
        using IDisposable value = kind switch {
            IWorkDocumentKind.Pages => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Pages, null, token).ConvertToWord(options, cancellationToken: token).RequireCompleteEditableReconstruction(),
            IWorkDocumentKind.Numbers => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Numbers, null, token).ConvertToExcel(options, cancellationToken: token).RequireCompleteEditableReconstruction(),
            _ => IWorkSourceDocument.Load(stream, IWorkDocumentKind.Keynote, null, token).ConvertToPowerPoint(options, cancellationToken: token).RequireCompleteEditableReconstruction()
        };
    }

    private static void ConvertValue(string path, IWorkDocumentKind kind, IWorkConversionOptions options, CancellationToken token) {
        using IDisposable value = kind switch {
            IWorkDocumentKind.Pages => IWorkSourceDocument.Load(path, IWorkDocumentKind.Pages, null, token).ConvertToWord(options, cancellationToken: token).RequireCompleteEditableReconstruction(),
            IWorkDocumentKind.Numbers => IWorkSourceDocument.Load(path, IWorkDocumentKind.Numbers, null, token).ConvertToExcel(options, cancellationToken: token).RequireCompleteEditableReconstruction(),
            _ => IWorkSourceDocument.Load(path, IWorkDocumentKind.Keynote, null, token).ConvertToPowerPoint(options, cancellationToken: token).RequireCompleteEditableReconstruction()
        };
    }
}
