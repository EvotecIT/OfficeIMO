namespace OfficeIMO.Reporting.Model;

internal sealed class ReportImageItem : ReportItem {
    private readonly byte[] _image;

    internal ReportImageItem(ReportRectangle rectangle, byte[] image) : base(rectangle) => _image = image;
    internal byte[] Bytes => _image;
    internal string? Name { get; init; }
    /// <summary>The name of the picture among the definition's embedded images.</summary>
    internal string? ResourceName { get; init; }
    /// <summary>The picture's width divided by its height, when it keeps its proportions inside the box.</summary>
    internal double? KeptAspectRatio { get; init; }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(InteractionWork);
        if (Rectangle.Left + Rectangle.Width > availableWidth + .001 || Rectangle.Height > availableBandHeight + .001) {
            throw new ReportException("REPORT_IMAGE_BOUNDS", "Image", "The positioned image exceeds the containing report area.");
        }
        var placed = Rectangle with { Top = 0 };
        if (KeptAspectRatio is double ratio) {
            placed = ratio * placed.Height > placed.Width
                ? placed with { Height = placed.Width / ratio } : placed with { Width = placed.Height * ratio };
        }
        yield return new ReportBand(Rectangle.Height, new[] { new PlacedReportImage(placed, _image) {
            RepeatOnHorizontalPages = RepeatOnHorizontalPages,
            ToolTip = ToolTip,
            Hyperlink = Hyperlink
        } });
    }
}
