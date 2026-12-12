using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportSubreportItem ReadPositionedSubreport(CrystalRecordReader records, CrystalRecordReader source, int start,
        ushort bandType) {
        var band = bandType switch {
            0x008d => ReportBandKind.ReportHeader,
            0x0091 => ReportBandKind.PageHeader,
            0x008f => ReportBandKind.ReportFooter,
            0x0095 => ReportBandKind.Detail,
            _ => throw Unsupported("The linked child is outside a supported positioned band.")
        };
        if (_positionedSubreports is null
            || !_positionedSubreports.InvocationsByOffset.TryGetValue(start, out var invocation)
            || invocation.Site.Band != band) {
            throw Unsupported("The linked object does not identify a validated positioned invocation.");
        }
        bool legacyPageHeader = UsesLegacyPositionedLayout && band == ReportBandKind.PageHeader;
        var geometry = source.ReadRecord(0x009e, Schema);
        double width = Points(geometry.ReadInt32());
        double height = Points(geometry.ReadInt32());
        Require(width > 0 && height > 0 && geometry.Consume(new byte[8]) && ReadString(geometry) == invocation.Site.ObjectName,
            "Linked object geometry");
        Require(geometry.ReadSignedInt32() == -1 && geometry.ReadRecord(0x0151, Schema).Remaining == 0
            && geometry.ReadRecord(0x0165, Schema).Remaining == 0 && ReadString(geometry).Length == 0
            && geometry.Matches(legacyPageHeader ? [.. new byte[11], 1, 0] : [.. new byte[11], 1, 0, .. Enumerable.Repeat(byte.MaxValue, 8)]),
            "Linked object bounds and embedded metadata");
        Require(source.ReadInt32() == invocation.Subdocument, "Linked subdocument identifier");

        var (left, top) = ReadObjectPosition(records);
        var format = records.ReadRecord(0x00fd, Schema);
        // Detail and footer links were checked by the invocation reader. A page
        // header still needs its whole object format and border validated here.
        bool validateFormat = invocation.Links.Count == 0 || band == ReportBandKind.PageHeader;
        if (validateFormat) {
            Require(CrystalSubreportReader.MatchesGrowingChildFormat(format.ReadRecord(0x00fc, Schema), invocation.Site.Band),
                "Header or independent child object format");
            ReadUnsetReferences(format, legacyPageHeader ? 11 : 14);
            Require(format.Remaining == 0, "Header or independent child format boundary");
        }
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        int verticalBorders = border.ReadUInt16();
        int topBorder = border.ReadNarrow();
        int bottomBorder = border.ReadNarrow();
        bool frame = legacyPageHeader && verticalBorders == 0x0101 && topBorder == 1 && bottomBorder == 1;
        Require((frame || verticalBorders == 0) && topBorder is 0 or 1 && bottomBorder is 0 or 1 && border.Consume(new byte[6]),
            "Linked object border and fill");
        int color = border.ReadInt32();
        Require(color <= 0xffffff && border.ReadSignedInt32() == -1
            && border.Matches([0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Linked object border and fill");
        if (validateFormat) {
            ReadUnsetReferences(wrapper, 11);
            Require(wrapper.Remaining == 0, "Header or independent child border boundary");
        }

        // The invocation reader validated the remaining records and the closing tag within this span.
        int remaining = invocation.RecordSpan.Length - (records.Position - start);
        Require(remaining > 0 && remaining <= records.Remaining, "Linked object boundary");
        records.Skip(remaining);
        if (!validateFormat) BindRecordScope(bandType);
        return new ReportSubreportItem(new ReportRectangle(left, top, width, height), invocation.Site) {
            Frame = frame ? new ReportBoxStroke(ToRgb(color), 1) : null,
            TopRuleRgb = !frame && topBorder == 1 ? ToRgb(color) : null,
            BottomRuleRgb = !frame && bottomBorder == 1 ? ToRgb(color) : null
        };
    }
}
