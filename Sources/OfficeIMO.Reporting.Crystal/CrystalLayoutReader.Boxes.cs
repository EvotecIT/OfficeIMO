using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem? ReadBox(CrystalRecordReader records, CrystalRecordReader source, ushort bandType, int bandIndex) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var (width, designHeight) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema),
            allowLegacyShortGeometry: UsesLegacyPositionedLayout && bandType == 0x0091, out bool legacyPageHeader);
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double endOffset = Points(drawing.ReadWideNarrow());
        var (left, startOffset) = ReadObjectPosition(records);
        Require(source.Remaining == 2, "Box coordinates or options");
        int boxOptions = source.ReadUInt16();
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
            && drawing.Matches([0, 0]) && (opaqueHeaderBox || outlinedFooterBox || spanningHeaderBox || boxOptions == 1),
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
            Require(border.Consume([1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255]),
                "Spanning box fill or edge styles");
            int stroke = border.ReadInt32();
            Require(stroke > 0 && border.Matches([1, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]), "Spanning box border options");
            _spanningBoxes.Add(new ReportSpanningBox(0x008d, 0x008f, left, right, startOffset, endOffset, Points(stroke)));
        }
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ad, Schema).Remaining == 0, "Conditional box");
        return item;
    }

    private ReportFilledBox ReadBoxAppearance(CrystalRecordReader border, ReportRectangle bounds, bool opaqueHeaderBox, bool outlined,
        bool roundedHeaderOutline = false, bool transparentOutline = false) {
        Require(border.Consume(outlined ? [1, 1, 1, 1, 0, 0, 0, 0, 0, 0] : new byte[10]), "Filled box stroke or shadow");
        int color = border.ReadInt32();
        Require(outlined ? color <= 0xffffff : color == 0, "Filled box stroke color");
        int fill = border.ReadSignedInt32();
        int prefix = (int)((uint)fill >> 24);
        double strokeWidth = Points(border.ReadInt32());
        Require((roundedHeaderOutline || transparentOutline ? fill == -1 : prefix == (opaqueHeaderBox ? 0xff : 0)) && border.ReadNarrow() == 1
            && border.ReadUInt16() == 0 && border.ReadNarrow() == 1, "Filled box fill or shape");
        double shortSide = Math.Min(bounds.Width, bounds.Height);
        Require(!outlined || (strokeWidth > 0 && strokeWidth < shortSide), "Filled box stroke width");
        double radius = Points(border.ReadWideNarrow());
        Require(radius == Points(border.ReadWideNarrow()) && (roundedHeaderOutline ? radius > 0 && radius <= shortSide
                : radius <= (_isVersionFourteen && !opaqueHeaderBox && !outlined ? shortSide : shortSide / 2)
                    && (!outlined || radius == 0))
            && border.ReadInt32() == 0 && border.Remaining == 0, "Filled box rounding");
        return new ReportFilledBox(bounds, roundedHeaderOutline || transparentOutline ? null : ToRgb(fill & 0xffffff), Math.Min(radius, shortSide / 2)) {
            Stroke = outlined ? new ReportBoxStroke(ToRgb(color), strokeWidth) : null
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
