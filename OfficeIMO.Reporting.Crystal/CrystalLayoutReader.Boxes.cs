using System.Text;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private static readonly byte[] GroupHeaderBoxFormatTail = [
        0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 11,
        .. Encoding.ASCII.GetBytes("Fit to box\0")
    ];

    private ReportItem? ReadBox(CrystalRecordReader records, CrystalRecordReader source, ushort bandType, int bandIndex) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var (width, designHeight) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema));
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double endOffset = Points(drawing.ReadWideNarrow());
        var (left, startOffset) = ReadObjectPosition(records);
        bool groupHeaderBox = bandType == 0x0097 && bandIndex == 0 && source.Matches([255, 255]);
        Require(designHeight > 0 && right > left && Math.Abs(right - left - width) < .001
            && drawing.Matches([0, 0]) && (groupHeaderBox || source.Matches([0, 1])), "Box coordinates or options");

        bool inBand = groupHeaderBox || (bandType == 0x0091 && bandIndex == 0 && endSection == 1);
        // The qualified spanning sequence is report header, page header, details, report footer.
        Require(inBand || (bandType == 0x008d && endSection == 3), "Box section reference");
        Require(ReadObjectFormat(records, out bool canGrow, groupHeaderBox ? GroupHeaderBoxFormatTail : AnchoredObjectFormatTail,
            allowZeroExtension: inBand && !groupHeaderBox) == 0
            && !canGrow, "Box object options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        ReportItem? item = inBand
            ? ReadFilledBox(border, new ReportRectangle(left, startOffset, width, designHeight), endOffset, groupHeaderBox)
            : null;
        if (inBand) {
            RegisterInBandDrawing(bandType, bandIndex, endSection, right);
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

    private ReportFilledBox ReadFilledBox(CrystalRecordReader border, ReportRectangle bounds, double endOffset, bool groupHeaderBox) {
        Require(Math.Abs(bounds.Top + bounds.Height - endOffset) < .001, "In-band box endpoints");
        Require(border.Consume(new byte[14]), "In-band box stroke or shadow");
        int fill = border.ReadSignedInt32();
        int prefix = (int)((uint)fill >> 24);
        Require(prefix == (groupHeaderBox ? 0xff : 0) && border.ReadInt32() >= 0 && border.ReadNarrow() == 1
            && border.ReadUInt16() == 0 && border.ReadNarrow() == 1, "In-band box fill or shape");
        double radius = Points(border.ReadWideNarrow());
        Require(radius == Points(border.ReadWideNarrow()) && radius <= Math.Min(bounds.Width, bounds.Height) / 2
            && border.ReadInt32() == 0 && border.Remaining == 0, "In-band box rounding");
        return new ReportFilledBox(bounds, ToRgb(fill & 0xffffff), radius);
    }
}
