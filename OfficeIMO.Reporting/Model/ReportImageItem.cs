namespace OfficeIMO.Reporting.Model;

internal sealed class ReportImageItem : ReportItem {
    private readonly byte[] _image;

    internal ReportImageItem(ReportRectangle rectangle, byte[] image) : base(rectangle) => _image = image;
    internal byte[] Bytes => _image;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(InteractionWork);
        if (Rectangle.Left + Rectangle.Width > availableWidth + .001 || Rectangle.Height > availableBandHeight + .001) {
            throw new ReportException("REPORT_IMAGE_BOUNDS", "Image", "The positioned image exceeds the containing report area.");
        }
        yield return new ReportBand(Rectangle.Height, new[] { new PlacedReportImage(Rectangle with { Top = 0 }, _image) {
            RepeatOnHorizontalPages = RepeatOnHorizontalPages,
            ToolTip = ToolTip,
            Hyperlink = Hyperlink
        } });
    }
}
