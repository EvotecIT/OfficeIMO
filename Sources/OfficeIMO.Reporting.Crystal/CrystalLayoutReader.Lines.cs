using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private int? _inlineVerticalLineEndSection;

    private ReportItem? ReadLine(CrystalRecordReader records, CrystalRecordReader source, ushort bandType,
        int bandIndex, bool printAtPageBottom) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        bool legacyLine = UsesLegacyPositionedLayout;
        var (width, height) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema), allowLegacyShortGeometry: legacyLine);
        bool vertical = width == 0 && height > 0;
        bool inlineVertical = vertical && legacyLine && _embeddedBand == ReportBandKind.PageHeader && bandType == 0x008d;
        Require(height == 0 || vertical, "Non-horizontal drawing line");
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double bottom = Points(drawing.ReadWideNarrow());
        var (left, top) = ReadObjectPosition(records);
        bool footerRule = vertical && _isVersionFourteen && bandType == 0x008f;
        if (vertical) {
            bool matchesSections = inlineVertical ? _inlineVerticalLineEndSection.GetValueOrDefault(endSection) == endSection
                : footerRule ? Math.Abs(bottom - top - height) < .001
                : bandType == 0x0091 && endSection == 2;
            Require(matchesSections && right == left
                && drawing.Matches([0, 0]) && source.Matches([0, 0]), "Vertical line section reference or coordinates");
        } else {
            bool headerRule = _isVersionFourteen && !_subreport && bandType == 0x0091 && drawing.Remaining == 2
                && drawing.PeekByte(1) == 1;
            Require(bottom == top && right > left && Math.Abs(right - left - width) < .001
                && drawing.Matches([0, headerRule ? (byte)1 : (byte)0]) && source.Matches([0, 1]),
                "Spanning or extended drawing line");
            RegisterInBandDrawing(bandType, bandIndex, endSection, right);
        }
        Require(ReadObjectFormat(records, out bool canGrow, vertical ? AnchoredObjectFormatTail : null,
            conditionCount: vertical && !footerRule ? 11 : 14, allowLegacyProperties: !vertical) == 0 && !canGrow, "Drawing line options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        byte[] edges = border.ReadBytes(4);
        bool supportedStyle = vertical ? edges.SequenceEqual(new byte[] { 1, 0, 0, 0 })
            : edges[0] == 0 && edges[1] == 0 && edges[2] is (1 or 4) && edges[3] == 0;
        Require(supportedStyle && border.Consume([0, 0, 0, 0, 0, 0]),
            "Customized drawing line");
        int color = border.ReadSignedInt32();
        // Crystal 14 can prefix the BGR stroke with an opaque alpha byte.
        bool opaqueColor = _isVersionFourteen && !vertical && (uint)color >> 24 == 0xff;
        bool supportedColor = vertical && !footerRule ? color == 0 : color is >= 0 and <= 0xffffff || opaqueColor;
        Require(supportedColor && border.ReadSignedInt32() == -1, "Drawing line color or fill");
        int stroke = border.ReadInt32();
        Require(border.Matches([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), "Extended drawing stroke");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ab, Schema).Remaining == 0, "Conditional drawing line");
        if (vertical) {
            Require(stroke > 0, "Vertical line stroke width");
            if (footerRule) {
                double thickness = Points(stroke);
                Require(left >= thickness / 2 && thickness < height, "In-band vertical rule bounds");
                RegisterInBandDrawing(bandType, bandIndex, endSection, right + thickness / 2);
                // A vertical solid stroke is centered on its authored x coordinate.
                return new ReportFilledBox(new ReportRectangle(left - thickness / 2, top, thickness, height), ToRgb(color), 0);
            }
            if (inlineVertical) _inlineVerticalLineEndSection = endSection;
            _pageVerticalLines.Add(new ReportPageVerticalLine(inlineVertical ? ReportHeaderAnchor(bandIndex) : 0x0091,
                0x0095, 0x008f, left, top, bottom, Points(stroke)) {
                // In version 12 a one-point rule can straddle the last detail edge.
                // Keep its authored endpoint. The paginator also checks the physical page.
                EndsOnBandEdge = _isVersionTwelve && !inlineVertical && stroke == 20
            });
            return null;
        }
        var dashStyle = edges[2] == 4 ? OfficeStrokeDashStyle.Dot : OfficeStrokeDashStyle.Solid;
        bool sharedBandBoundary = printAtPageBottom || (bandType == 0x008d && bandIndex > 0)
            || ((legacyLine || _isVersionEleven) && bandType == 0x0095);
        return new ReportHorizontalRule(new ReportRectangle(left, top, width, 0), stroke == 0 ? 0.5 : Points(stroke),
            ToRgb(color & 0xffffff), dashStyle) {
            // The outer edge of the nested subtotal stroke extends a quarter point into the preceding band.
            AllowedTopOverlap = HasNestedBands && bandType == 0x0099 && top == .5 && stroke == 30 && edges[2] == 1 ? .25
                : sharedBandBoundary && top == 0 && edges[2] == 1 && stroke == 20 ? .5
                : _isVersionFourteen && bandType == 0x008f && bandIndex > 0 && printAtPageBottom
                    && top == .4 && edges[2] == 1 && stroke == 20 ? .1 : 0
        };
    }

    private void ValidateVerticalLineBands(IReadOnlyList<ReportPositionedBandItem> reportHeaders,
        IReadOnlyList<ReportPositionedBandItem> pageHeaders, IReadOnlyList<ReportPositionedBandItem> details) {
        Require(!_hasGroupBands && HasOneAuthoredBand(0x0095) && details.Count == 1, "Vertical line section order or visibility");
        if (UsesLegacyPositionedLayout && _embeddedBand == ReportBandKind.PageHeader && _pageVerticalLines.All(line => line.StartBand != 0x0091)) {
            Require(!_authoredBandCounts.TryGetValue(0x0091, out int pageHeaderCount) || pageHeaderCount == 0,
                "Inline vertical rules with authored page headers");
            Require(Bands(0x0093).Count == 0, "Inline vertical rules with physical page footers");
            Require(_inlineVerticalLineEndSection == _authoredBandCounts[0x008d], "Inline vertical line detail section reference");
            var headerAnchors = reportHeaders.Where(band => !band.HasSectionSuppression && !band.SuppressesIfBlank && !band.UnderlaysFollowing)
                .Select(band => band.AnchorAt(0)).OfType<ReportBandAnchor>().ToDictionary(anchor => anchor.Id, anchor => anchor.Height);
            Require(_pageVerticalLines.All(line => headerAnchors.TryGetValue(line.StartBand, out double height) && line.StartOffset <= height
                && line.EndOffset <= details[0].Rectangle.Height), "Inline vertical line anchored band bounds");
        } else {
            Require(HasOneAuthoredBand(0x008d) && HasOneAuthoredBand(0x0091) && pageHeaders.Count == 1, "Vertical line section order or visibility");
            Require(_pageVerticalLines.All(line => line.StartOffset <= pageHeaders[0].Rectangle.Height &&
                line.EndOffset <= details[0].Rectangle.Height + line.EndAllowance), "Vertical line anchored band bounds");
        }
    }
}
