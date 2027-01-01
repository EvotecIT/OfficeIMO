using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem? ReadBox(CrystalRecordReader records, CrystalRecordReader source, ushort bandType, int bandIndex) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var (width, designHeight) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema),
            allowLegacyShortGeometry: UsesLegacyPositionedLayout && bandType == 0x0091, out bool legacyPageHeader);
        var (endSection, rightTwips, bottomTwips, placement, boxOptions) = ReadDrawingAnchor(drawing, source);
        double right = Points(rightTwips);
        double endOffset = Points(bottomTwips);
        var (left, startOffset) = ReadObjectPosition(records);
        bool groupHeaderBox = bandType == 0x0097 && bandIndex == 0 && boxOptions == 0xffff;
        bool opaquePageHeaderBox = _isVersionFourteen && !_subreport && bandType == 0x0091 && boxOptions == 0xffff;
        bool opaqueReportHeader = _isVersionFourteen && !_subreport && bandType == 0x008d && boxOptions == 0xffff
            && endSection == bandIndex;
        bool opaqueHeaderBox = groupHeaderBox || opaquePageHeaderBox || opaqueReportHeader;
        bool outlinedFooterBox = bandType == 0x0093 && boxOptions == 0xffff;
        bool headerBox = bandType == 0x008d && boxOptions == 1 && endSection == bandIndex;
        bool footerOutline = _isVersionFourteen && bandType == 0x008f && boxOptions == 1;
        bool spanningHeaderBox = bandType == 0x008d && boxOptions == 0xffff;
        Require(designHeight > 0 && right > left && Math.Abs(right - left - width) < .001
            && placement == 0 && (opaqueHeaderBox || outlinedFooterBox || spanningHeaderBox || boxOptions == 1),
            "Box coordinates or options");

        bool inBand = opaqueReportHeader || groupHeaderBox || outlinedFooterBox || headerBox || footerOutline || bandType == 0x0091;
        // The older unfilled spanning frame uses report header, page header, details and report footer.
        Require(inBand || spanningHeaderBox || (bandType == 0x008d && endSection == 3), "Box section reference");
        Require(ReadObjectFormat(records, out bool canGrow, opaqueHeaderBox ? FitToBoxObjectFormatTail : AnchoredObjectFormatTail,
            allowZeroExtension: inBand && !opaqueHeaderBox, allowLegacyProperties: legacyPageHeader) == 0
            && !canGrow, "Box object options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        ReportItem? item = null;
        var bounds = new ReportRectangle(left, startOffset, width, designHeight);
        if (inBand) {
            Require(Math.Abs(startOffset + designHeight - endOffset) < .001, "In-band box endpoints");
            bool roundedHeaderOutline = headerBox && border.PeekByte(0) != 0;
            item = ReadBoxAppearance(border, bounds, opaqueHeaderBox, outlinedFooterBox || roundedHeaderOutline || footerOutline || legacyPageHeader,
                roundedHeaderOutline, transparentOutline: legacyPageHeader || footerOutline);
            Require(!(opaquePageHeaderBox || opaqueReportHeader) || item is ReportFilledBox { CornerRadius: 0 }, "Opaque page-header box rounding");
            RegisterInBandDrawing(bandType, bandIndex, endSection, right);
        } else if (spanningHeaderBox) {
            Require(endSection > bandIndex && endSection < _authoredBandCounts[0x008d], "Spanning report-header box section reference");
            var box = ReadBoxAppearance(border, bounds, opaqueHeaderBox: false, outlined: true);
            var outline = box.Stroke!.Value;
            _spanningBoxes.Add(new ReportHeaderSpanningBox(ReportHeaderAnchor(bandIndex), ReportHeaderAnchor(endSection),
                left, right, startOffset, endOffset, outline.Thickness, box.FillRgb!.Value, outline.Rgb));
        } else {
            Require(border.Remaining == 34, "Spanning box border options");
            var paint = ReadBoxPaint(border);
            Require(paint is { Outlined: true, Color: 0, Fill: -1 }, "Spanning box fill or edge styles");
            Require(paint is { Stroke: > 0, Radius: 0 }, "Spanning box border options");
            _spanningBoxes.Add(new ReportSpanningBox(0x008d, 0x008f, left, right, startOffset, endOffset, Points(paint.Stroke)));
        }
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ad, Schema).Remaining == 0, "Conditional box");
        return item;
    }

    private ReportFilledBox ReadBoxAppearance(CrystalRecordReader border, ReportRectangle bounds, bool opaqueHeaderBox, bool outlined,
        bool roundedHeaderOutline = false, bool transparentOutline = false) {
        var paint = ReadBoxPaint(border);
        Require(paint.Outlined == outlined, "Filled box stroke or shadow");
        int prefix = (int)((uint)paint.Fill >> 24);
        double strokeWidth = Points(paint.Stroke);
        Require(roundedHeaderOutline || transparentOutline ? paint.Fill == -1 : prefix == (opaqueHeaderBox ? 0xff : 0),
            "Filled box fill or shape");
        double shortSide = Math.Min(bounds.Width, bounds.Height);
        Require(!outlined || (strokeWidth > 0 && strokeWidth < shortSide), "Filled box stroke width");
        double radius = Points(paint.Radius);
        Require(roundedHeaderOutline ? radius > 0 && radius <= shortSide
            : radius <= (_isVersionFourteen && !opaqueHeaderBox && !outlined ? shortSide : shortSide / 2)
                && (!outlined || radius == 0), "Filled box rounding");
        return new ReportFilledBox(bounds, roundedHeaderOutline || transparentOutline ? null : ToRgb(paint.Fill & 0xffffff),
            Math.Min(radius, shortSide / 2)) {
            Stroke = outlined ? new ReportBoxStroke(paint.Color, strokeWidth) : null
        };
    }

    private void ValidateSpanningReportHeaderBoxes(IReadOnlyList<ReportPositionedBandItem> headers, double width) {
        if (!_spanningBoxes.Any(box => box is ReportHeaderSpanningBox)) return;
        var anchors = new Dictionary<int, ReportPositionedBandItem>();
        foreach (var band in headers) {
            if (band.AnchorAt(0) is { } anchor) anchors.Add(anchor.Id, band);
        }
        foreach (var box in _spanningBoxes.OfType<ReportHeaderSpanningBox>()) {
            _token.ThrowIfCancellationRequested();
            Require(HasEndpoint(box.StartBand, box.StartOffset) && HasEndpoint(box.EndBand, box.EndOffset),
                "Spanning report-header box anchor bounds or visibility");
            Require(box.Right <= width + .001, "Spanning report-header box printable width");
        }

        bool HasEndpoint(int id, double offset) => anchors.TryGetValue(id, out var band)
            && !band.HasSectionSuppression && !band.SuppressesIfBlank && offset <= band.Rectangle.Height + .001;
    }
}
