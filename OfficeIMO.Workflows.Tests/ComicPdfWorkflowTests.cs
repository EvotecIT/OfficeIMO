using OfficeIMO.Archives;
using OfficeIMO.Pdf;
using System.IO.Compression;

namespace OfficeIMO.Workflows.Tests;

public sealed class ComicPdfWorkflowTests {
    [Theory]
    [InlineData("cb7")]
    [InlineData("cbr")]
    [InlineData("cbt")]
    public async Task ComicConversionKeepsEachNativePageCanvasInPdf(string format) {
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour." + format);
        DirectoryInfo directory = Directory.CreateTempSubdirectory("officeimo-comic-route-");
        try {
            string output = Path.Combine(directory.FullName, "comic.pdf");
            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = output,
                ConversionRouteId = $"ebook-{format}-pdf"
            });

            Assert.True(result.Succeeded, result.Summary);
            using PdfDocument pdf = PdfDocument.Load(output);
            Assert.Collection(pdf.Pages,
                cover => Assert.Equal((75D, 112.5D), cover.GetPageSize()),
                second => Assert.Equal((90D, 120D), second.GetPageSize()),
                third => Assert.Equal((108D, 135D), third.GetPageSize()));
        } finally {
            directory.Delete(recursive: true);
        }
    }

    [Theory]
    [InlineData("cbt")]
    [InlineData("cb7")]
    [InlineData("cbr")]
    public async Task ComicArchiveExportsToCbzWithOriginalPageBytesAndComicInfo(string format) {
        string fixtureRoot = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        string source = Path.Combine(fixtureRoot, "harbour." + format);
        DirectoryInfo directory = Directory.CreateTempSubdirectory("officeimo-cbz-output-");
        try {
            string output = Path.Combine(directory.FullName, "harbour.cbz");
            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = output,
                ConversionRouteId = $"ebook-{format}-cbz"
            });

            Assert.True(result.Succeeded, result.Summary);
            using ZipArchive expected = ZipFile.OpenRead(Path.Combine(fixtureRoot, "harbour.cbz"));
            using ZipArchive actual = ZipFile.OpenRead(output);
            Assert.Equal(new[] { "cover.png", "page2.png", "page10.png", "ComicInfo.xml" }, actual.Entries.Select(entry => entry.FullName));
            foreach (ZipArchiveEntry entry in actual.Entries) {
                using Stream original = expected.GetEntry(entry.FullName)!.Open();
                using Stream exported = entry.Open();
                using var originalBytes = new MemoryStream();
                using var exportedBytes = new MemoryStream();
                original.CopyTo(originalBytes);
                exported.CopyTo(exportedBytes);
                Assert.Equal(originalBytes.ToArray(), exportedBytes.ToArray());
            }
        } finally {
            directory.Delete(recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DiskBackedCbtFailurePreservesExistingOutputAndRemovesStage(bool cancelAtPublication) {
        using var cancellation = new CancellationTokenSource();
        DirectoryInfo directory = Directory.CreateTempSubdirectory("officeimo-cbt-publication-");
        try {
            string source = Path.Combine(directory.FullName, "harbour.cbt");
            string output = Path.Combine(directory.FullName, "harbour.cbz");
            byte[] tar = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbt"));
            if (!cancelAtPublication) {
                int header = Enumerable.Range(1, tar.Length / 512 - 1).Select(block => block * 512)
                    .Single(offset => tar.AsSpan(offset, 9).SequenceEqual("page2.png"u8));
                tar.AsSpan(header + 148, 6).Fill((byte)'0');
            }
            File.WriteAllBytes(source, tar);
            byte[] original = [4, 2, 7];
            File.WriteAllBytes(output, original);

            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = output,
                ConversionRouteId = "ebook-cbt-cbz", ConflictPolicy = OfficePublicationPolicy.Replace
            }, progress: cancelAtPublication ? new CancelComicPublication(cancellation) : null,
                cancellationToken: cancellation.Token);

            if (cancelAtPublication) {
                Assert.Equal(OfficeWorkflowStatus.Cancelled, result.Status);
                Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ConversionOutputReopened);
            } else {
                Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
                Assert.Contains("TAR header checksum", result.Summary, StringComparison.Ordinal);
            }
            Assert.Equal(original, File.ReadAllBytes(output));
            Assert.Empty(directory.GetFiles(".*.tmp"));
        } finally {
            directory.Delete(recursive: true);
        }
    }

    private sealed class CancelComicPublication(CancellationTokenSource cancellation) : IProgress<OfficeWorkflowProgress> {
        public void Report(OfficeWorkflowProgress value) {
            if (value.Stage == "publish") cancellation.Cancel();
        }
    }

    [Fact]
    public async Task CompressedRarComicFailsWithTheEntryAndCodecDiagnosticBeforePublishingPdf() {
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour-compressed.cbr");
        DirectoryInfo directory = Directory.CreateTempSubdirectory("officeimo-cbr-compressed-");
        try {
            string output = Path.Combine(directory.FullName, "comic.pdf");
            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = output,
                ConversionRouteId = "ebook-cbr-pdf"
            });

            Assert.False(result.Succeeded);
            OfficeWorkflowDiagnostic failure = Assert.Single(result.Diagnostics, item => item.Code == "WorkflowFailed");
            Assert.Equal(nameof(Rar5CompressionNotSupportedException), failure.Details["exceptionType"]);
            Assert.Contains("ComicInfo.xml", failure.Message, StringComparison.Ordinal);
            Assert.Contains("method 3", failure.Message, StringComparison.Ordinal);
            Assert.Contains("131072-byte dictionary", failure.Message, StringComparison.Ordinal);
            Assert.False(File.Exists(output));
        } finally {
            directory.Delete(recursive: true);
        }
    }

}
