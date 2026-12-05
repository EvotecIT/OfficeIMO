using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportHorizontalRule? ReadLine(CrystalRecordReader records, CrystalRecordReader source, ushort bandType,
        int bandIndex, bool printAtPageBottom) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        bool legacyLine = _isVersionTen && !_subreport;
        var (width, height) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema), allowLegacyHorizontal: legacyLine);
        bool vertical = width == 0 && height > 0;
        Require(height == 0 || vertical, "Non-horizontal drawing line");
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double bottom = Points(drawing.ReadWideNarrow());
        var (left, top) = ReadObjectPosition(records);
        if (vertical) {
            Require(bandType == 0x0091 && endSection == 2 && right == left
                && drawing.Matches([0, 0]) && source.Matches([0, 0]), "Vertical line section reference or coordinates");
        } else {
            Require(bottom == top && right > left && Math.Abs(right - left - width) < .001
                && drawing.Matches([0, 0]) && source.Matches([0, 1]), "Spanning or extended drawing line");
            RegisterInBandDrawing(bandType, bandIndex, endSection, right);
        }
        Require(ReadObjectFormat(records, out bool canGrow, vertical ? AnchoredObjectFormatTail : null,
            conditionCount: vertical ? 11 : 14, allowLegacyProperties: !vertical) == 0 && !canGrow, "Drawing line options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        byte[] edges = border.ReadBytes(4);
        bool supportedStyle = vertical ? edges.SequenceEqual(new byte[] { 1, 0, 0, 0 })
            : edges[0] == 0 && edges[1] == 0 && edges[2] is (1 or 4) && edges[3] == 0;
        Require(supportedStyle && border.Consume([0, 0, 0, 0, 0, 0]),
            "Customized drawing line");
        int color = border.ReadSignedInt32();
        Require(color is >= 0 and <= 0xffffff && (!vertical || color == 0)
            && border.ReadSignedInt32() == -1, "Drawing line color or fill");
        int stroke = border.ReadInt32();
        Require(border.Matches([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), "Extended drawing stroke");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ab, Schema).Remaining == 0, "Conditional drawing line");
        if (vertical) {
            Require(stroke > 0, "Vertical line stroke width");
            _pageVerticalLines.Add(new ReportPageVerticalLine(0x0091, 0x0095, 0x008f, left, top, bottom, Points(stroke)));
            return null;
        }
        var dashStyle = edges[2] == 4 ? OfficeStrokeDashStyle.Dot : OfficeStrokeDashStyle.Solid;
        bool sharedBandBoundary = printAtPageBottom || (bandType == 0x008d && bandIndex > 0) || (legacyLine && bandType == 0x0095);
        return new ReportHorizontalRule(new ReportRectangle(left, top, width, 0), stroke == 0 ? 0.5 : Points(stroke), ToRgb(color), dashStyle) {
            CenteredOnBandTop = sharedBandBoundary && top == 0 && edges[2] == 1 && stroke == 20
        };
    }
}
