using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportSubreportItem ReadPositionedSubreport(CrystalRecordReader records, CrystalRecordReader source, int start,
        ushort bandType) {
        if (bandType is not (0x008f or 0x0095) || _positionedSubreports is null
            || !_positionedSubreports.InvocationsByOffset.TryGetValue(start, out var invocation)
            || invocation.Site.Band != (bandType == 0x0095 ? ReportBandKind.Detail : ReportBandKind.ReportFooter)) {
            throw Unsupported("The linked object does not identify a validated positioned invocation.");
        }
        var geometry = source.ReadRecord(0x009e, Schema);
        double width = Points(geometry.ReadInt32());
        double height = Points(geometry.ReadInt32());
        Require(width > 0 && height > 0 && geometry.Consume(new byte[8]) && ReadString(geometry) == invocation.Site.ObjectName,
            "Linked object geometry");
        Require(geometry.ReadSignedInt32() == -1 && geometry.ReadRecord(0x0151, Schema).Remaining == 0
            && geometry.ReadRecord(0x0165, Schema).Remaining == 0 && ReadString(geometry).Length == 0
            && geometry.Matches([.. new byte[11], 1, 0, .. Enumerable.Repeat(byte.MaxValue, 8)]),
            "Linked object bounds and embedded metadata");
        Require(source.ReadInt32() == invocation.Subdocument, "Linked subdocument identifier");

        var (left, top) = ReadObjectPosition(records);
        records.ReadRecord(0x00fd, Schema); // The linked-data reader validated the formatting and references.
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        int verticalBorders = border.ReadUInt16();
        int topBorder = border.ReadNarrow();
        int bottomBorder = border.ReadNarrow();
        Require(verticalBorders == 0 && topBorder is 0 or 1 && bottomBorder is 0 or 1 && border.Consume(new byte[6]),
            "Linked object border and fill");
        int color = border.ReadInt32();
        Require(color <= 0xffffff && border.ReadSignedInt32() == -1
            && border.Matches([0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Linked object border and fill");

        // ReadLinkedData has validated every later record in this exact invocation span, including its closing tag.
        int remaining = invocation.RecordSpan.Length - (records.Position - start);
        Require(remaining > 0 && remaining <= records.Remaining, "Linked object boundary");
        records.Skip(remaining);
        BindRecordScope(bandType);
        return new ReportSubreportItem(new ReportRectangle(left, top, width, height), invocation.Site) {
            TopRuleRgb = topBorder == 1 ? ToRgb(color) : null,
            BottomRuleRgb = bottomBorder == 1 ? ToRgb(color) : null
        };
    }
}
