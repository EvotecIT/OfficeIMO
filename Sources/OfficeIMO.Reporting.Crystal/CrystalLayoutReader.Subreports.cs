using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private void ValidateSharedNumberLayout() {
        var details = Bands(0x0095);
        Require(details.Count == 1 && !details[0].HasSectionSuppression && !details[0].SuppressesIfBlank,
            "Shared number detail visibility");
        if (_subreport) {
            Require(_embeddedBand == ReportBandKind.Detail && HasSingleUse(details[0], SharedNumberRole.Update),
                "Linked running value placement");
        } else {
            var headers = Bands(0x008d);
            var footers = Bands(0x008f);
            Require(headers.Count == 1 && footers.Count == 1 && HasSingleUse(headers[0], SharedNumberRole.Reset)
                && HasSingleUse(footers[0], SharedNumberRole.Total)
                && details[0].Items.OfType<ReportSubreportItem>().Count() == 1, "Shared number reset and total placement");
        }

        static bool HasSingleUse(ReportPositionedBandItem band, SharedNumberRole role) {
            if (band.HasSectionSuppression || band.SuppressesIfBlank) return false;
            var uses = band.Items.OfType<ReportTextItem>()
                .Where(text => text.Runs.OfType<CrystalSharedNumberExpression>().Any(run => run.Role == role)).ToArray();
            return uses.Length == 1 && uses[0].Runs.Count == 1 && !uses[0].HasTextConditions && uses[0].DisplayText is null;
        }
    }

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
            && CrystalSubreportReader.MatchesChildBounds(geometry, legacyPageHeader),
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
        bool detailFrame = band == ReportBandKind.Detail && invocation.Links.Count == 1 && invocation.Links[0].SelectionField.HasValue;
        bool frame = (legacyPageHeader || detailFrame) && verticalBorders == 0x0101 && topBorder == 1 && bottomBorder == 1;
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
            ExpandedFromOnDemand = invocation.IsOnDemand,
            Frame = frame ? new ReportBoxStroke(ToRgb(color), 1) : null,
            TopRuleRgb = !frame && topBorder == 1 ? ToRgb(color) : null,
            BottomRuleRgb = !frame && bottomBorder == 1 ? ToRgb(color) : null
        };
    }
}
