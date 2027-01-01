using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportDetailColumns? ReadDetailColumns(CrystalRecordReader record) {
        Require(ReadString(record).Length == 0 && ReadString(record).Length == 0, "Multi-column layout");
        int width = record.ReadInt32();
        int height = record.ReadInt32();
        int horizontalGap = record.ReadInt32();
        int verticalGap = record.ReadInt32();
        if (width == 0 && height == 0 && horizontalGap == 0 && verticalGap == 0) return null;
        Require(_isVersionEleven && !_subreport && width > 0 && height == 0, "Multi-column layout");
        Require(record.ReadNarrow() == 0 && record.ReadUInt16() == 0 && record.Remaining == 0,
            "Multi-column printing direction or options");
        return new ReportDetailColumns(Points(width), Points(horizontalGap), Points(verticalGap));
    }

    private void ValidateMailingLabelBands(IReadOnlyList<ReportPositionedBandItem> details, ReportDetailColumns columns,
        double printableWidth) {
        Require(columns.Count(printableWidth) > 0, "Mailing label width");
        Require(!_hasGroupBands && _positionedSubreports is null && _spanningBoxes.Count == 0 && _pageVerticalLines.Count == 0
            && _placedPrintCounter is null && !_requiresPageHeaderRecord && !_requiresPageFooterRecord && !Bands(0x008d).Any(band => band.UnderlaysFollowing),
            "Mailing label band placement");
        Require(details.Count > 0 && _authoredBandCounts.TryGetValue(0x0095, out int authored) && authored == details.Count,
            "Mailing label detail count");
        foreach (var detail in details) {
            _token.ThrowIfCancellationRequested();
            Require(detail is { Rectangle.Height: > 0, PageBreakBefore: ReportPageBreak.None, HasSectionSuppression: false,
                SuppressesIfBlank: false, RestartPageNumberAfter: false, Background: null, BackgroundRgb: null }
                && detail.Items.All(item => item is ReportTextItem), "Mailing label detail section");
            Require(detail.Items.Cast<ReportTextItem>().All(item =>
                item.Rectangle.Left + item.Rectangle.Width + item.Appearance.ShadowOffset <= columns.Width + .001),
                "Mailing label textbox width");
        }
    }
}
