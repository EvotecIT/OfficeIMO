namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentStamper {
    /// <summary>Reads editable settings for watermarks created by this API, with their current page selections.</summary>
    public IReadOnlyList<PdfWatermarkOptions> ReadWatermarks(CancellationToken cancellationToken = default) =>
        PdfStamper.ReadWatermarks(_document.GetBytesForOperation(cancellationToken), _document.ReadOptions, cancellationToken);
    /// <summary>
    /// Adds or revises a text or image watermark with a centered rotation origin and common opacity,
    /// placement, and page-selection options. Reusing an identifier replaces that watermark on the
    /// requested pages and removes its previous occurrences on other pages. An unchanged foreground
    /// or background setting preserves its position relative to other page content.
    /// </summary>
    public void Watermark(PdfWatermarkOptions options, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(options, nameof(options));
        options.CancellationToken.ThrowIfCancellationRequested();
        PdfWatermarkOptions snapshot = options.Clone();
        snapshot.Validate();
        if (snapshot.PageShare is { } share) FitToPages(snapshot, share);
        _document.Adopt(ContentCore((canvas, page) => {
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
                    rotation: -snapshot.Rotation);
            } else {
                canvas.TextBox(snapshot.Text, x, y, width, height,
                    new PdfCanvasTextBoxStyle {
                        Font = snapshot.Font, FontSize = snapshot.FontSize * Math.Min(fitX, fitY), TextColor = snapshot.Color,
                        Alignment = OfficeAlignment.Center, VerticalAlignment = OfficeTextVerticalAlignment.Center,
                        PaddingLeft = global::OfficeIMO.OfficeLength.Zero, PaddingRight = global::OfficeIMO.OfficeLength.Zero, PaddingTop = global::OfficeIMO.OfficeLength.Zero, PaddingBottom = global::OfficeIMO.OfficeLength.Zero, Background = null, BorderColor = null, BorderWidth = global::OfficeIMO.OfficeLength.Points(0D)
                    }, -snapshot.Rotation);
            }
        }, new PdfCanvasStampOptions {
            CancellationToken = snapshot.CancellationToken,
            ContentIdentifier = snapshot.Id,
            WatermarkSettings = snapshot,
            RenderingOptions = snapshot.RenderingOptionsSnapshot,
            TargetPages = snapshot.TargetPages, Opacity = snapshot.Opacity, BehindContent = snapshot.BehindContent
        }, null, cancellationToken: cancellationToken));
    }

    /// <summary>Sizes the watermark for the smallest target page, because one watermark serves all of them.</summary>
    private void FitToPages(PdfWatermarkOptions watermark, double share) {
        const double smallestText = 6D, turnedLimit = 0.95D, probe = 20D;
        PdfDocumentInfo info = _document.Inspect(watermark.CancellationToken);
        IEnumerable<PdfPageInfo> targets = watermark.TargetPages is null ? info.Pages
            : watermark.TargetPages.Resolve(info.PageCount).Distinct().Select(number => info.Pages[number - 1]);
        PdfPageInteractionMap[] pages = targets.GroupBy(static page => (page.Width, page.Height, page.RotationDegrees))
            .Select(group => _document.GetEditingInteractions(group.First().PageNumber)).ToArray();
        if (pages.Length == 0) return;
        double pageWidth = pages.Min(static page => page.Width), pageHeight = pages.Min(static page => page.Height);
        double cosine = Math.Abs(Math.Cos(watermark.Rotation * Math.PI / 180D)), sine = Math.Abs(Math.Sin(watermark.Rotation * Math.PI / 180D));
        // The largest scale at which a turned box of this size stays on the page.
        double Turned(double width, double height) => sine < 1E-9D ? double.MaxValue
            : turnedLimit * Math.Min(pageWidth / (width * cosine + height * sine), pageHeight / (width * sine + height * cosine));

        if (watermark.ImageBytes is { } image) {
            (int imageWidth, int imageHeight) = PdfWatermarkOptions.DisplayedImageSize(image);
            double scale = Math.Min(Turned(imageWidth, imageHeight), share * Math.Min(pageWidth / imageWidth, pageHeight / imageHeight));
            watermark.Width = global::OfficeIMO.OfficeLength.Points(imageWidth * scale);
            watermark.Height = global::OfficeIMO.OfficeLength.Points(imageHeight * scale);
        } else {
            var probeSize = global::OfficeIMO.OfficeLength.Points(probe);
            var style = new PdfCanvasTextBoxStyle { Font = watermark.Font, FontSize = probeSize };
            double measured = style.MeasureLine(new PdfTextRun(watermark.Text, standardFont: watermark.Font, fontSize: probeSize),
                watermark.RenderingOptionsSnapshot ?? new PdfCreateOptions())?.Advance ?? probe * watermark.Text.Length * 0.6D;
            double perPoint = Math.Max(measured, 1D) / probe, width = pageWidth * share;
            // As wide as its share of the page, but never so tall that a short word fills it.
            double size = Math.Min(Turned(perPoint, 1D), Math.Min(width * 0.96D / perPoint, pageHeight * share * 0.25D));
            if (size < smallestText) throw new ArgumentException("The words are too long for a watermark of this size. Choose a larger size or fewer words.");
            watermark.FontSize = global::OfficeIMO.OfficeLength.Points(size);
            watermark.Width = global::OfficeIMO.OfficeLength.Points(width);
            watermark.Height = global::OfficeIMO.OfficeLength.Points(size * 1.5D);
        }
        watermark.PageShare = null;
    }
}
