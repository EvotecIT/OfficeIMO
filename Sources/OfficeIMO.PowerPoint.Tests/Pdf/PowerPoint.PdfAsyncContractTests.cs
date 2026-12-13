using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointPdfAsyncContractTests {
    [Fact]
    public async Task PdfAsyncSavesPerformIoAndDoNotTurnCancellationIntoFailureResults() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTextBox("Async PowerPoint PDF",global::OfficeIMO.OfficeLength.Points(36),global::OfficeIMO.OfficeLength.Points(36),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(48));
        using var output = new MemoryStream();

        await presentation.SaveAsPdfAsync(output);

        Assert.Equal("%PDF-", System.Text.Encoding.ASCII.GetString(output.ToArray(), 0, 5));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            presentation.SaveAsPdfAsync(new MemoryStream(), cancellationToken: cancellation.Token));
    }

    [Fact]
    public async Task PdfImportAsyncPassesCancellationIntoSemanticReconstruction() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Cancellation probe"))
            .ToBytes();
        using var cancellation = new CancellationTokenSource();
        var stage = new CancelingSemanticStage(cancellation);
        var options = PdfPowerPointExportOptions.CreateEditableTables();
        options.ReadOptions = new PdfLoadOptions {
            Pipeline = new PdfUnderstandingPipelineOptions { SemanticClassification = stage }
        };
        using var output = new MemoryStream();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            PdfDocument.Load(pdf).SaveAsPowerPointAsync(output, options, cancellation.Token));

        Assert.True(stage.ObservedSemanticCancellation);
    }

    [Fact]
    public async Task PdfImportAsyncPassesMethodCancellationIntoSaveStage() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Save cancellation probe"))
            .ToBytes();
        using var cancellation = new CancellationTokenSource();
        var options = PdfPowerPointExportOptions.CreateEditableContent();
        using var output = new CancelOnWriteStream(cancellation);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            PdfDocument.Load(pdf).SaveAsPowerPointAsync(output, options, cancellation.Token));

        Assert.True(output.ObservedOptionToken);
    }

    [Fact]
    public void LogicalPdfImportHonorsMethodCancellation() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Logical cancellation probe"))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocument.Load(pdf).Read();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var options = PdfPowerPointExportOptions.CreateEditableTables();

        Assert.ThrowsAny<OperationCanceledException>(() =>
            logical.ConvertToPowerPointWithEvidence(options, cancellation.Token));
    }

    private sealed class CancelingSemanticStage : IPdfSemanticClassificationStage {
        private readonly CancellationTokenSource _cancellation;

        internal CancelingSemanticStage(CancellationTokenSource cancellation) {
            _cancellation = cancellation;
        }

        internal bool ObservedSemanticCancellation { get; private set; }

        public IReadOnlyList<PdfUnderstandingSemanticElement> Classify(
            PdfUnderstandingPageContext context,
            IReadOnlyList<PdfUnderstandingRegion> orderedRegions) {
            _cancellation.Cancel();
            try {
                context.ThrowIfCancellationRequested();
            } catch (OperationCanceledException) {
                ObservedSemanticCancellation = true;
                throw;
            }

            return Array.Empty<PdfUnderstandingSemanticElement>();
        }
    }

    private sealed class CancelOnWriteStream : MemoryStream {
        // Saves to a stream that can seek finish once they start.
        public override bool CanSeek => false;
        private readonly CancellationTokenSource _cancellation;

        internal CancelOnWriteStream(CancellationTokenSource cancellation) {
            _cancellation = cancellation;
        }

        internal bool ObservedOptionToken { get; private set; }

        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            _cancellation.Cancel();
            ObservedOptionToken = cancellationToken == _cancellation.Token;
            cancellationToken.ThrowIfCancellationRequested();
            return base.WriteAsync(buffer, offset, count, cancellationToken);
        }

#if NET6_0_OR_GREATER
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) {
            _cancellation.Cancel();
            ObservedOptionToken = cancellationToken == _cancellation.Token;
            cancellationToken.ThrowIfCancellationRequested();
            return base.WriteAsync(buffer, cancellationToken);
        }
#endif
    }
}
