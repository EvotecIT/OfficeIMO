using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Mhtml;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfConversionOutputContracts {
    [Fact]
    public void HtmlStreamSavesObserveCancellationWhenOutputBegins() {
        using var cancellation = new CancellationTokenSource();
        using var destination = new CancelWhenOutputBeginsStream(cancellation);
        HtmlConversionDocument html = HtmlConversionDocument.Parse("<p>Cancel after HTML conversion</p>");
        Assert.Throws<OperationCanceledException>(() => html.SaveAsPdf(destination, cancellationToken: cancellation.Token));
        Assert.True(destination.OutputBegan);
        Assert.Equal(0, destination.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HtmlAndItsStylesheetShareTheOutputLimit(bool async) {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-pdf-html-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            PdfDocument created = PdfDocument.Create();
            created.Content.Paragraph(p => p.AddText("HTML output"));
            PdfDocument pdf = PdfDocument.Load(new MemoryStream(created.ToBytes()));
            string path = Path.Combine(directory, "page.html");
            PdfHtmlExportOptions Options(long limit) => new() {
                DocumentOutput = { Shell = OfficeHtmlShell.Document, DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile }, MaxOutputBytes = limit
            };
            pdf.SaveAsHtml(path, Options(OfficeOutputOptions.DefaultMaxOutputBytes));
            string[] written = Directory.GetFiles(directory);
            Assert.Equal(2, written.Length);
            long total = written.Sum(file => new FileInfo(file).Length);
            foreach (string file in written) File.Delete(file);

            if (async) await Assert.ThrowsAnyAsync<Exception>(() => pdf.SaveAsHtmlAsync(path, Options(total - 1)));
            else Assert.ThrowsAny<Exception>(() => pdf.SaveAsHtml(path, Options(total - 1)));

            Assert.Empty(Directory.GetFiles(directory));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void MhtmlSynchronousConversionObservesCancellationDuringHtmlPolicyEvaluation() {
        using var cancellation = new CancellationTokenSource();
        bool evaluatedPolicy = false;
        var options = new HtmlPdfExportOptions();
        options.UrlPolicy.ResolvedUrlTransform = value => {
            evaluatedPolicy = true;
            cancellation.Cancel();
            return value;
        };
        var mhtml = MhtmlDocument.Create("<a href='https://example.test/next'>Linked text</a>");
        Assert.Throws<OperationCanceledException>(() => mhtml.ToPdf(options, out _, cancellation.Token));
        Assert.True(evaluatedPolicy);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PowerPointFileOutputsRetainTheirDestination(bool asyncOutput) {
        using PdfDocument generated = PdfDocument.Create();
        generated.Content.Paragraph(p => p.AddText("Presentation output"));
        using PdfDocument opened = PdfDocument.Load(new MemoryStream(generated.ToBytes()));
        var options = PdfPowerPointExportOptions.CreateEditableTables();
        string path = Path.Combine(Path.GetTempPath(), "officeimo-output-contract-" + Guid.NewGuid().ToString("N") + ".pptx");
        try {
            OfficeConversionReport report = asyncOutput
                ? await opened.SaveAsPowerPointAsync(path, options)
                : opened.SaveAsPowerPoint(path, options);
            Assert.Equal(path, report.OutputPath);
            Assert.True(new FileInfo(path).Length > 0);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void PdfOutputPreservesOverwriteRewindAndOwnership() {
        using PdfDocument pdf = PdfDocument.Create();
        pdf.Content.Paragraph(p => p.AddText("Output contract"));
        using var destination = new MemoryStream();
        destination.Write(new byte[50000], 0, 50000);
        destination.Position = 37;
        pdf.Save(destination);
        Assert.Equal(0, destination.Position);
        Assert.True(destination.Length < 50000);
        using PdfDocument reopened = PdfDocument.Load(new MemoryStream(destination.ToArray()));
        Assert.Contains("Output contract", reopened.ExtractText());
        Assert.True(destination.CanWrite);
    }

    [Fact]
    public void WordPdfOutputUsesTheSameStreamPolicy() {
        using var word = WordDocument.Create();
        word.AddParagraph("Word output contract");
        using var destination = new MemoryStream();
        destination.Write(new byte[50000], 0, 50000);
        destination.Position = 37;
        word.SaveAsPdf(destination);
        Assert.Equal(0, destination.Position);
        Assert.True(destination.Length < 50000);
        Assert.True(destination.CanWrite);
        Assert.Contains("Word output contract", PdfDocument.Load(new System.IO.MemoryStream(destination.ToArray())).Read().Text);
    }

    [Fact]
    public void SharedOutputGuardRejectsFailureAndReverseSaveRetainsTypedEvidence() {
        var failure = OfficeOutputResult<PdfConversionReport>.FromFailure(null, new IOException("Write failed"));
        Assert.False(((IOfficeResult)failure).Succeeded);
        Assert.ThrowsAny<InvalidOperationException>(() => failure.ThrowIfLoss());

        PdfDocument pdf = PdfDocument.Create();
        pdf.Content.Paragraph(p => p.AddText("HTML output"));
        using var destination = new MemoryStream();
        OfficeConversionReport result = PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes())).SaveAsHtml(destination);
        Assert.Null(result.OutputPath);
        Assert.True(result.ItemsWritten > 0);
        Assert.Contains("HTML output", System.Text.Encoding.UTF8.GetString(destination.ToArray()));
        Assert.True(destination.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CancellationDuringLayoutPropagatesThroughByteAndResultSaves(bool saveResult) {
        using var cancellation = new CancellationTokenSource();
        bool enteredLayout = false;
        PdfDocument pdf = PdfDocument.Create();
        pdf.Content.Deferred(_ => {
            enteredLayout = true;
            cancellation.Cancel();
            return content => content.Paragraph(p => p.AddText("Canceled during layout"));
        });
        var conversion = new PdfDocumentConversionResult(pdf, new PdfConversionReport());
        using var destination = new MemoryStream();
        if (saveResult) {
            Assert.Throws<OperationCanceledException>(() => conversion.TrySaveWithEvidence(destination, cancellation.Token));
        } else {
            Assert.Throws<OperationCanceledException>(() => conversion.ToBytes(cancellation.Token));
        }
        Assert.True(enteredLayout);
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public void MarkdownCancellationReachesPdfRenderingAndDoesNotChangeReusableOptions() {
        using var cancellation = new CancellationTokenSource();
        bool enteredLayout = false;
        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCreateOptions {
                TextLineBreakCallback = text => {
                    enteredLayout = true;
                    cancellation.Cancel();
                    return Array.Empty<int>();
                }
            }
        };
        MarkdownDocument markdown = MarkdownDocument.Create();
        markdown.AddParagraph(new string('x', 1000));
        Assert.Throws<OperationCanceledException>(() => (markdown.ToPdf(options, cancellation.Token)).ToBytes());
        Assert.True(enteredLayout);
        Assert.NotEmpty((markdown.ToPdf(options)).ToBytes());
    }

    private sealed class CancelWhenOutputBeginsStream(CancellationTokenSource cancellation) : MemoryStream {
        public bool OutputBegan { get; private set; }
        public override bool CanWrite {
            get {
                OutputBegan = true;
                cancellation.Cancel();
                return base.CanWrite;
            }
        }
    }
}
