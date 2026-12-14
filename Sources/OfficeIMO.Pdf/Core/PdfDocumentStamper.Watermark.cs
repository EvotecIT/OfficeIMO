namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentStamper {
    /// <summary>Reads editable settings for watermarks created by this API, with their current page selections.</summary>
    public IReadOnlyList<PdfWatermarkOptions> ReadWatermarks(PdfLoadOptions? readOptions = null) =>
        ReadWatermarks(readOptions, CancellationToken.None);
    /// <summary>Reads editable watermark settings with cooperative cancellation.</summary>
    public IReadOnlyList<PdfWatermarkOptions> ReadWatermarks(PdfLoadOptions? readOptions, CancellationToken cancellationToken) =>
        PdfStamper.ReadWatermarks(_document.GetBytesForOperation(cancellationToken), readOptions ?? _document.ReadOptions, cancellationToken);
    /// <summary>
    /// Adds or revises a text or image watermark with a centered rotation origin and common opacity,
    /// placement, and page-selection options. Reusing an identifier replaces that watermark on the
    /// requested pages and removes its previous occurrences on other pages. An unchanged foreground
    /// or background setting preserves its position relative to other page content.
    /// </summary>
    public PdfDocument Watermark(PdfWatermarkOptions options, PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(options, nameof(options));
        options.CancellationToken.ThrowIfCancellationRequested();
        PdfWatermarkOptions snapshot = options.Clone();
        snapshot.Validate();
        return Content((canvas, page) => {
            // A centered watermark shrinks to fit a smaller page; images keep their aspect ratio and text scales with the box.
            double fitX = snapshot.X is null ? Math.Min(1D, page.Width.ToPoints() / snapshot.Width.ToPoints()) : 1D;
            double fitY = snapshot.Y is null ? Math.Min(1D, page.Height.ToPoints() / snapshot.Height.ToPoints()) : 1D;
            if (snapshot.ImageBytes is not null) fitX = fitY = Math.Min(fitX, fitY);
            global::OfficeIMO.OfficeLength width = snapshot.Width * fitX;
            global::OfficeIMO.OfficeLength height = snapshot.Height * fitY;
            global::OfficeIMO.OfficeLength x = snapshot.X ?? (page.Width - width) * 0.5D;
            global::OfficeIMO.OfficeLength y = snapshot.Y ?? (page.Height - height) * 0.5D;
            if (snapshot.ImageBytes is { } image) {
                canvas.Image(image, x, y, width, height,
                    rotationAngle: -snapshot.RotationDegrees);
            } else {
                canvas.TextBox(snapshot.Text, x, y, width, height,
                    new PdfCanvasTextBoxStyle {
                        Font = snapshot.Font, FontSize = snapshot.FontSize * Math.Min(fitX, fitY), TextColor = snapshot.Color,
                        Alignment = OfficeAlignment.Center, VerticalAlignment = OfficeTextVerticalAlignment.Center,
                        PaddingX = global::OfficeIMO.OfficeLength.Points(0D), PaddingY = global::OfficeIMO.OfficeLength.Points(0D), Background = null, BorderColor = null, BorderWidth = global::OfficeIMO.OfficeLength.Points(0D)
                    }, -snapshot.RotationDegrees);
            }
        }, new PdfCanvasStampOptions {
            CancellationToken = snapshot.CancellationToken,
            ContentIdentifier = snapshot.Id,
            WatermarkSettings = snapshot,
            TargetPages = snapshot.TargetPages, Opacity = snapshot.Opacity, BehindContent = snapshot.BehindContent
        }, readOptions, cancellationToken: cancellationToken);
    }
}
