using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportTextItem ReadObject(CrystalRecordReader records, bool detail) {
        var source = records.ReadRecord(out ushort tag, out ushort? schema);
        Require(schema == Schema && tag is 0x00a5 or 0x009f, "Unsupported band object");
        var geometry = source.ReadRecord(0x009e, Schema);
        double width = Points(geometry.ReadInt32());
        double height = Points(geometry.ReadInt32());
        for (int i = 0; i < 4; i++) Require(geometry.ReadWideNarrow() == 0, "Extended object bounds");
        ReadString(geometry);
        Require(geometry.ReadSignedInt32() == -1, "Linked object metadata");
        Require(geometry.ReadRecord(0x0151, Schema).Remaining == 0, "Embedded object definition");
        geometry.ReadRecord(0x0165, Schema);
        Require(ReadString(geometry).Length == 0, "Repository-linked object");
        var position = records.ReadRecord(0x00be, Schema);
        double left = Points(position.ReadWideNarrow());
        double top = Points(position.ReadWideNarrow());
        Require(position.Remaining == 0 && width > 0 && height > 0, "Object geometry");
        bool right = ReadObjectFormat(records);
        ReadPlainBorder(records);

        CrystalStaticExpression expression;
        string? numberFormat = null;
        double size;
        bool bold;
        if (tag == 0x00a5) {
            source.Skip(8);
            Require(source.ReadUInt16() == 1, "Multiple text paragraphs");
            var paragraph = records.ReadRecord(0x00c0, Schema);
            Require(paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0
                && paragraph.ReadNarrow() == 1 && paragraph.ReadUInt16() == 0 && paragraph.ReadUInt16() == 1
                && paragraph.ReadNarrow() == 0 && paragraph.ReadInt32() == 65536 && !right, "Styled text paragraph");
            var text = records.ReadRecord(0x00c2, Schema);
            expression = new CrystalStaticExpression(ReadString(text));
            Require(text.ReadInt32() == 0 && text.Remaining == 0, "Text character spacing");
            (size, bold) = ReadFont(records);
            records.ReadRecord(0x00c3, Schema);
            records.ReadRecord(0x00c1, Schema);
            records.ReadRecord(0x00a6, Schema);
        } else {
            var field = ReadFieldReference(source);
            Require(source.ReadUInt16() == 0 && source.ReadUInt16() == 0 && source.ReadUInt16() == 0,
                "Highlighted or embedded field override");
            Require(source.ReadUInt16() == field.Index && source.ReadNarrow() == field.Pool, "Conflicting field indexes");
            bool sum = field.Pool == 2;
            Require(sum ? !detail && field.Index < _sums.Count : detail && field.Pool == 0 && field.Index < _catalog.Fields.Count,
                "Unresolved field or summary scope");
            var resolved = _catalog.Fields[sum ? _sums[field.Index] : field.Index];
            Require(sum || resolved.Name == field.Name, "Conflicting qualified field name");
            expression = new CrystalStaticExpression(field.Name, resolved.Name, sum ? resolved.Type : null);
            (size, bold) = ReadFont(records);
            numberFormat = ReadFieldFormats(records, resolved.Type);
            records.ReadRecord(0x00a0, Schema);
        }

        return new ReportTextItem(new ReportRectangle(left, top, width, height), new[] { expression }, size,
            right ? ReportTextAlignment.Right : ReportTextAlignment.Left, bold, numberFormat);
    }

    private void ReadSectionFormat(CrystalRecordReader records, bool populated, ushort? band, bool areaLevel) {
        var wrapper = records.ReadRecord(0x00ff, Schema);
        var format = wrapper.ReadRecord(0x00fe, Schema);
        format.ReadNarrow();
        format.Skip(4);
        int visible = format.ReadUInt16();
        int show = format.ReadUInt16();
        Require(!populated || (visible == 1 && show == 1), "Suppressed band");
        int before = format.ReadUInt16();
        int after = format.ReadUInt16();
        // A report header opens the first page, and the footer areas already close or anchor their page.
        Require((before == 0 || (areaLevel && band == 0x008d && before == 1))
            && (after == 0 || (areaLevel && (band is 0x008f or 0x0093) && after == 1)), "Explicit page breaks");
        format.Skip(2); // Band-level keep-together is implemented by atomic band measurement.
        Require(format.ReadUInt16() == 0 && format.ReadUInt16() == 0, "Suppress-blank or reset-page band");
        int atBottom = format.ReadUInt16();
        Require((atBottom == 0 || (areaLevel && band == 0x0093 && atBottom == 1)) && format.ReadUInt16() == 0, "Conditional band layout");
        Require(format.ReadSignedInt32() == -1, "Band background color");
        format.Skip(8);
        Require(ReadString(format).Length == 0, "Band styling");
        format.Skip(7);
        Require(format.ReadInt32() == 0, "Per-page record limit");
        ReadUnsetReferences(wrapper, 14);
        Require(wrapper.Remaining == 0, "Extra conditional band properties");
    }

    private bool ReadObjectFormat(CrystalRecordReader records) {
        var wrapper = records.ReadRecord(0x00fd, Schema);
        var format = wrapper.ReadRecord(0x00fc, Schema);
        Require(format.ReadUInt16() == 1, "Suppressed object");
        int alignment = format.ReadNarrow();
        Require(alignment is 0 or 3 && format.ReadNarrow() == 6, "Object alignment");
        Require(format.ReadUInt16() == 1 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0, "Growing object");
        Require(ReadString(format).Length == 0 && ReadString(format).Length == 0
            && format.ReadUInt16() == 0 && ReadString(format).Length == 0, "Object hyperlink, rotation, or style");
        ReadUnsetReferences(wrapper, 14);
        Require(wrapper.Remaining == 0, "Extra conditional object properties");
        return alignment == 3;
    }

    private void ReadPlainBorder(CrystalRecordReader records) {
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        for (int i = 0; i < 4; i++) Require(border.ReadNarrow() == 0, "Visible object border");
        for (int i = 0; i < 3; i++) Require(border.ReadUInt16() == 0, "Object shadow or compacted border");
        border.Skip(4);
        Require(border.ReadSignedInt32() == -1, "Object background color");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0, "Extra conditional border properties");
    }

    private (double Size, bool Bold) ReadFont(CrystalRecordReader records) {
        var wrapper = records.ReadRecord(0x0101, Schema);
        var color = wrapper.ReadRecord(0x0100, Schema);
        Require(color.ReadInt32() == 0, "Colored text");
        ReadUnsetReferences(wrapper, 6);
        Require(wrapper.Remaining == 0, "Extra conditional font properties");
        var font = records.ReadRecord(0x0008, Schema);
        string name = ReadString(font);
        Require(name is "Arial" or "Helvetica", "Standard sans-serif font substitution");
        for (int i = 0; i < 3; i++) font.ReadNarrow();
        font.Skip(2); // The twip size retains the fractional part of the size in points.
        for (int i = 0; i < 3; i++) Require(font.ReadUInt16() == 0, "Decorated text");
        int weight = font.ReadUInt16();
        int size = font.ReadInt32();
        Require(weight is 400 or 700 && size > 0, "Font weight or size");
        records.ReadRecord(0x0102, Schema);
        return (Points(size), weight == 700);
    }

    private string? ReadFieldFormats(CrystalRecordReader records, CrystalSavedFieldType type) {
        records.ReadRecord(0x00ea, Schema);
        var common = records.ReadRecord(0x00f1, Schema);
        var defaultFormat = common.ReadRecord(0x00f0, Schema);
        Require(defaultFormat.ReadUInt16() == 0, "Duplicate-value suppression");
        ReadUnsetReferences(common, 1);
        var numeric = records.ReadRecord(0x00f9, Schema);
        string? numberFormat = null;
        if (type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.Int32) {
            var format = numeric.ReadRecord(0x00f8, Schema);
            Require(format.ReadUInt16() == 0 && format.ReadNarrow() == 1, "Numeric zero or negative-value layout");
            int grouping = format.ReadUInt16();
            Require(grouping is 0 or 1 && format.ReadUInt16() == 1, "Numeric grouping or leading zero");
            int decimals = format.ReadUInt16();
            Require(decimals <= 8 && format.ReadNarrow() == 9 && format.ReadNarrow() == 0
                && format.ReadUInt16() == 0 && format.ReadNarrow() == 0, "Numeric rounding or currency symbol");
            Require(ReadString(format) == "," && ReadString(format) == ".", "Numeric separators");
            ReadString(format);
            Require(format.ReadUInt16() == 0 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0
                && ReadString(format) == "<Default Format>", "Clipped, signed, or custom zero values");
            ReadUnsetReferences(numeric, 14);
            numberFormat = (grouping == 1 ? "N" : "F") + decimals.ToString(CultureInfo.InvariantCulture);
        } else {
            Require(type == CrystalSavedFieldType.String, "Date or time field formatting");
        }
        records.ReadRecord(0x00f9, Schema);
        records.ReadRecord(0x00ef, Schema);
        records.ReadRecord(0x00f3, Schema);
        records.ReadRecord(0x00f7, Schema);
        records.ReadRecord(0x00f5, Schema);
        var stringWrapper = records.ReadRecord(0x00fb, Schema);
        if (type == CrystalSavedFieldType.String) {
            var format = stringWrapper.ReadRecord(0x00fa, Schema);
            Require(format.ReadNarrow() == 1 && format.ReadInt32() == 0 && format.ReadInt32() == 0 && format.ReadInt32() == 0
                && format.ReadUInt16() == 0 && format.ReadNarrow() == 0 && format.ReadNarrow() == 0
                && format.ReadInt32() == 65536 && format.ReadInt32() == 0 && format.ReadNarrow() == 0, "Styled string fields");
            ReadUnsetReferences(stringWrapper, 7);
        }
        records.ReadRecord(0x00eb, Schema);
        return numberFormat;
    }
}
