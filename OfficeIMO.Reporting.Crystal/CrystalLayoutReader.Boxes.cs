using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem? ReadBox(CrystalRecordReader records, CrystalRecordReader source, ushort bandType, int bandIndex) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var (width, designHeight) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema));
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double endOffset = Points(drawing.ReadWideNarrow());
        var (left, startOffset) = ReadObjectPosition(records);
        Require(designHeight > 0 && right > left && Math.Abs(right - left - width) < .001
            && drawing.Matches([0, 0]) && source.Matches([0, 1]), "Box coordinates or options");

        // Section indices are in print order. One report header precedes the first page header.
        bool inBand = bandType == 0x0091 && bandIndex == 0 && endSection == 1;
        // The qualified spanning sequence is report header, page header, details, report footer.
        Require(inBand || (bandType == 0x008d && endSection == 3), "Box section reference");
        Require(ReadObjectFormat(records, out bool canGrow, AnchoredObjectFormatTail, allowZeroExtension: inBand) == 0
            && !canGrow, "Box object options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        ReportItem? item = inBand
            ? ReadFilledBox(border, new ReportRectangle(left, startOffset, width, designHeight), endOffset)
            : null;
        if (!inBand) {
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

    private ReportFilledBox ReadFilledBox(CrystalRecordReader border, ReportRectangle bounds, double endOffset) {
        Require(Math.Abs(bounds.Top + bounds.Height - endOffset) < .001, "In-band box endpoints");
        Require(border.Consume(new byte[14]), "In-band box stroke or shadow");
        int fill = border.ReadSignedInt32();
        Require(fill is >= 0 and <= 0xffffff && border.ReadInt32() >= 0 && border.ReadNarrow() == 1
            && border.ReadUInt16() == 0 && border.ReadNarrow() == 1, "In-band box fill or shape");
        double radius = Points(border.ReadWideNarrow());
        Require(radius == Points(border.ReadWideNarrow()) && radius <= Math.Min(bounds.Width, bounds.Height) / 2
            && border.ReadInt32() == 0 && border.Remaining == 0, "In-band box rounding");
        _inBandPageHeaderBoxRight = Math.Max(_inBandPageHeaderBoxRight, bounds.Left + bounds.Width);
        return new ReportFilledBox(bounds, ToRgb(fill), radius);
    }
}
