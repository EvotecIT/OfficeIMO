using System.Text;
using OfficeIMO.AsciiDoc;
using Xunit;

namespace OfficeIMO.AsciiDoc.Tests;

public sealed class AsciiDocDocumentIOTests {
    [Fact]
    public void ParseAndLoadReturnTheDocumentAndReportReadDiagnostics() {
        const string source = "= Title\n\nBody\n";
        var reports = new List<OfficeConversionReport>();
        var options = new AsciiDocLoadOptions { OnReport = reports.Add };

        AsciiDocDocument parsed = AsciiDocDocument.Parse(source, options);
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(source));
        AsciiDocDocument loaded = AsciiDocDocument.Load(stream, options);

        Assert.Equal(source, parsed.ToAsciiDoc());
        Assert.Equal(source, loaded.ToAsciiDoc());
        Assert.Equal(2, reports.Count);
        Assert.All(reports, report => Assert.Equal(parsed.Diagnostics.Count, report.Diagnostics.Count));
    }

    [Fact]
    public void CreateWithPathSavesToThatPathWithoutWritingFirst() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-asciidoc-" + Guid.NewGuid().ToString("N") + ".adoc");
        try {
            using AsciiDocDocument document = AsciiDocDocument.Create(path);
            Assert.False(File.Exists(path));

            document.AddHeading(1, "Notes").AddParagraph("Body");
            document.Save();

            Assert.Equal(Path.GetFullPath(path), document.FilePath);
            Assert.Equal(document.ToAsciiDoc(), AsciiDocDocument.Load(path).ToAsciiDoc());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task StreamLifecycle_UsesCompleteArtifactsAndLeavesCallerStreamsOpen() {
        const string source = "= Title\n\nBody\n";
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(source));
        input.Position = 4;

        AsciiDocDocument loaded = await AsciiDocDocument.LoadAsync(input);

        Assert.Equal(4, input.Position);
        input.ReadByte();
        Assert.Equal(source, loaded.ToAsciiDoc());

        using var output = new MemoryStream(new byte[128], writable: true);
        output.Position = 19;
        await loaded.SaveAsync(output);

        Assert.Equal(0, output.Position);
        Assert.Equal(loaded.ToBytes(), output.ToArray());
        output.WriteByte(0);
    }

    [Fact]
    public async Task AsyncLifecycle_HonorsPreCanceledTokensWithoutMutatingStreams() {
        AsciiDocDocument document = AsciiDocDocument.Parse("Body\n");
        using var output = new MemoryStream(new byte[] { 1, 2, 3 });
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            document.SaveAsync(output, cancellationToken: cancellation.Token));

        Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
    }
}
