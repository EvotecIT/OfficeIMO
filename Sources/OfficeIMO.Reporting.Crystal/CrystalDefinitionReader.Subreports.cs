using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly Dictionary<int, (int Length, int Id, string? Name, int Count, bool OnDemand)> _embedded = [];

    // Keep an object partial until the invocation reader has bound this exact span,
    // including the child, its parameter ordinals and every link. A second cursor
    // protects later objects if a producer stores an unfamiliar placement.
    private void ReadEmbeddedObject(CrystalReportObject item, CrystalRecordReader geometry, CrystalRecordReader record,
        CrystalRecordReader records, int offset) {
        bool legacy = _major == 10 && _sectionEnd == 0x0092;
        bool placed = geometry.Remaining != 0;
        bool direct = _detail == DetailPart.SectionEnd;
        if (direct && (placed
            ? item.WidthTwips <= 0 || item.HeightTwips <= 0 || !_page.Options.HasValue || !_page.WidthTwips.HasValue
            : item.WidthTwips != 0 || item.HeightTwips != 0)) Unknown(offset);
        if (placed && !CrystalSubreportReader.MatchesChildBounds(geometry, legacy)) Unknown(offset);
        int id = record.ReadInt32();
        if (id == 0 || !CrystalSubreportReader.ReadInvocationSettings(record, out bool onDemand))
            throw new NotSupportedException();

        var cursor = records.Fork();
        var position = cursor.ReadRecord(0x00be, Schema);
        if (placed || position.Remaining > 0) {
            if (position.Remaining < 4) throw new NotSupportedException();
            ReadPosition(item, position);
            if (!placed) Unknown(offset);
        }
        var format = cursor.ReadRecord(0x00fd, Schema);
        if (placed || direct || format.Remaining > 0) {
            if (format.Remaining == 0) throw new NotSupportedException();
            var properties = format.ReadRecord(0x00fc, Schema);
            var band = CrystalSubreportReader.ReadBandKind((ushort)(_sectionEnd - 1));
            if (!CrystalSubreportReader.MatchesGrowingChildFormat(properties.Fork(), band)
                && (direct || band != ReportBandKind.Detail ||
                    !CrystalSubreportReader.MatchesGrowingChildFormat(properties, band, fieldSelection: true)))
                throw new NotSupportedException();
            item.CanGrow = true;
            item.Suppressed = false;
            item.BaseAlignment = "Left";
            ReadConditions(format, legacy ? 11 : 14, _objectConditions, static slot => slot == 0 ? CrystalPrintProperty.ObjectVisibility : null);
        }
        var border = cursor.ReadRecord(0x00ed, Schema);
        if (placed) {
            if (border.Remaining == 0 || !ReadFieldStyle(item, border, 0x00ed)) throw new NotSupportedException();
        } else if (direct || border.Remaining > 0) {
            if (border.Remaining == 0) throw new NotSupportedException();
            if (border.ReadRecord(0x00ec, Schema).Remaining != 0) throw new NotSupportedException();
            ReadConditions(border, 11, _objectConditions, static _ => null);
        }
        if (cursor.ReadRecord(0x0101, Schema).Remaining != 0 || cursor.ReadRecord(0x0008, Schema).Remaining != 0
            || cursor.ReadRecord(0x0102, Schema).Remaining != 0) throw new NotSupportedException();
        int count = CrystalSubreportReader.ReadLinkCount(cursor);
        if (direct && (count == 0 || (onDemand && !placed) || _objectConditions.Count != 0)) Unknown(offset);
        for (int i = 0; i < count; ++i) {
            token.ThrowIfCancellationRequested();
            cursor.ReadRecord(0x0106, Schema);
        }
        CrystalSubreportReader.ReadInvocationBoundary(cursor);
        _embedded.Add(offset, (cursor.Position - offset, id, item.Name, count, onDemand));
        records.Skip(cursor.Position - records.Position);
    }
}
