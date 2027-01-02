namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private int? _declaredSpecialFields;
    private int _specialFields;
    private int _directoryOffset;

    // Saved reports surround the declarations with boundary markers, the designer's state and the
    // history of the producers that saved the file. None of it changes the data or the printed page.
    private bool ReadMetadata(CrystalRecordReader record, ushort tag, ushort schema, int offset) {
        switch (tag) {
            // Boundaries without content of their own.
            case 0x0002 or 0x0065 or 0x0067 or 0x0114 or 0x0115 or 0x016b or 0x017a or 0x017c
                or 0x0189 or 0x018a or 0x018c or 0x018f or 0x0109 or 0x010b or 0x010e or 0x0110:
                return schema == Schema && record.Remaining == 0;
            case 0x0044 or 0x0062:
                return schema == 0x0701 && record.Remaining == 0;
            case 0x0001:
                return record.Remaining == 0 || record.Matches([0, 0]);
            case 0x0043:
                return schema == 0x0701 && (record.Remaining == 0 || record.Matches([0, 0]));
            case 0x0061: // Identifies the saved data streams.
                return schema == 0x0701 && record.Remaining is 0 or 8;
            case 0x016a:
                return record.Matches(new byte[5]);
            case 0x018b: // Interactive sort override.
                return record.Matches(new byte[4]);
            case 0x0070:
                if (_declaredSpecialFields is int declared && declared != _specialFields) Unknown(_directoryOffset);
                _declaredSpecialFields = null;
                return record.Remaining == 0;
            case 0x006f: {
                // Counts for the field directory. Only the special fields have no other declaration to check against.
                var counts = record.ReadRecord(0x006e, Schema);
                if (counts.Remaining != 20 || record.Remaining != 6) return false;
                counts.Skip(6);
                _directoryOffset = offset;
                _declaredSpecialFields = counts.ReadUInt16();
                return true;
            }
            case 0x0078: { // Special field, such as the print date or the page number.
                var field = record.ReadRecord(0x0071, Schema);
                _specialFields++;
                return budget.Text(field).Length == 0 && field.Remaining == 12 && record.Remaining == 1;
            }
            case 0x0107 or 0x0108 or 0x010a or 0x010d or 0x010f or 0x0112:
                // Rulers and guidelines of the designer.
                record.ReadRecord(tag switch { 0x0108 or 0x010a => 0x0107, 0x0112 => 0x0111, _ => 0x010c }, Schema);
                return record.Remaining is 0 or 8;
            case 0x0142: // Where a subreport was imported from, and when.
                budget.Text(record, literal: true);
                return record.Remaining == 18;
            case 0x015f: // Positions in the designer's table diagram.
                return true;
            case 0x017b or 0x0179: // Producer history.
                return record.Remaining == 4;
            case 0x0178:
                budget.Text(record, literal: true);
                budget.Text(record, literal: true);
                return record.Remaining == 0;
            default:
                return false;
        }
    }
}
