using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem ReadObject(CrystalRecordReader records, ushort bandType) {
        var source = records.ReadRecord(out ushort tag, out ushort? schema);
        Require(schema == Schema && tag is 0x00a5 or 0x009f or 0x00aa, "Unsupported band object");
        if (tag == 0x00aa) return ReadLine(records, source, bandType);
        var geometry = source.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        var (left, top) = ReadObjectPosition(records);
        Require(width > 0 && height > 0, "Object geometry");
        int alignmentCode = ReadObjectFormat(records);
        var alignment = alignmentCode == 3 ? ReportTextAlignment.Right : ReportTextAlignment.Left;
        var (topRule, bottomRule) = ReadHorizontalRules(records);

        CrystalStaticExpression expression;
        string? numberFormat = null;
        double size;
        bool bold;
        bool underline;
        bool isFieldHeading = false;
        if (tag == 0x00a5) {
            source.Skip(8);
            Require(source.ReadUInt16() == 1, "Multiple text paragraphs");
            Require(source.ReadInt32() == 0, "Text object options");
            int heading = source.ReadUInt16();
            Require(heading is 0 or 1 && source.Remaining == 0, "Text heading options");
            var paragraph = records.ReadRecord(0x00c0, Schema);
            Require(paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0, "Text paragraph indentation");
            int paragraphAlignment = paragraph.ReadNarrow();
            Require(paragraphAlignment is 1 or 2 or 3 && paragraph.ReadUInt16() == 0 && paragraph.ReadUInt16() == 1
                && paragraph.ReadNarrow() == 0 && paragraph.ReadInt32() == 65536, "Styled text paragraph");
            if (alignmentCode == 0) {
                alignment = paragraphAlignment == 3 ? ReportTextAlignment.Right
                    : paragraphAlignment == 2 ? ReportTextAlignment.Center : ReportTextAlignment.Left;
            }
            var text = records.ReadRecord(0x00c2, Schema);
            expression = new CrystalStaticExpression(ReadString(text));
            Require(text.ReadInt32() == 0 && text.Remaining == 0, "Text character spacing");
            (size, bold, underline) = ReadFont(records);
            records.ReadRecord(0x00c3, Schema);
            records.ReadRecord(0x00c1, Schema);
            if (heading == 1) {
                var headingTarget = records.ReadRecord(0x0166, Schema);
                Require(ReadString(headingTarget).Length != 0 && headingTarget.Remaining == 0, "Field heading reference");
                isFieldHeading = true;
            }
            records.ReadRecord(0x00a6, Schema);
        } else {
            Require(source.TryReadFieldObjectReference(_limits.MaxTextCharacters, ref _remainingCharacters, out var field),
                "Conflicting field references or unsupported field overrides");
            (expression, var fieldType, var explicitFormat) = ResolvePrintField(field, bandType);
            (size, bold, underline) = ReadFont(records);
            numberFormat = ReadFieldFormats(records, fieldType, explicitFormat);
            if (fieldType is CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
                && alignmentCode == 0) {
                alignment = ReportTextAlignment.NumericRight;
            }
            records.ReadRecord(0x00a0, Schema);
        }

        return new ReportTextItem(new ReportRectangle(left, top, width, height), new[] { expression }, size,
            alignment, bold, numberFormat, new ReportTextDecoration(underline, topRule, bottomRule), isFieldHeading);
    }

    private (double Width, double Height) ReadObjectSize(CrystalRecordReader geometry) {
        double width = Points(geometry.ReadInt32());
        double height = Points(geometry.ReadInt32());
        for (int i = 0; i < 4; i++) Require(geometry.ReadWideNarrow() == 0, "Extended object bounds");
        ReadString(geometry);
        Require(geometry.ReadSignedInt32() == -1, "Linked object metadata");
        Require(geometry.ReadRecord(0x0151, Schema).Remaining == 0, "Embedded object definition");
        geometry.ReadRecord(0x0165, Schema);
        Require(ReadString(geometry).Length == 0, "Repository-linked object");
        return (width, height);
    }

    private static (double Left, double Top) ReadObjectPosition(CrystalRecordReader records) {
        var position = records.ReadRecord(0x00be, Schema);
        double left = Points(position.ReadWideNarrow());
        double top = Points(position.ReadWideNarrow());
        Require(position.Remaining == 0, "Object position");
        return (left, top);
    }

    private ReportHorizontalRule ReadLine(CrystalRecordReader records, CrystalRecordReader source, ushort bandType) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var geometry = drawing.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        Require(height == 0 && geometry.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0,
            255, 255, 255, 255, 255, 255, 255, 255]), "Line object metadata");
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double bottom = Points(drawing.ReadWideNarrow());
        var (left, top) = ReadObjectPosition(records);
        Require((bandType, endSection) is (0x0091, 1) or (0x0095, 2)
            && bottom == top && right > left && Math.Abs(right - left - width) < .001
            && drawing.Matches([0, 0]) && source.Matches([0, 1]), "Spanning or extended drawing line");
        ReadObjectFormat(records);
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.Consume([0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255]), "Customized drawing line");
        int stroke = border.ReadInt32();
        Require(border.Matches([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), "Extended drawing stroke");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ab, Schema).Remaining == 0, "Conditional drawing line");
        return new ReportHorizontalRule(new ReportRectangle(left, top, width, 0), stroke == 0 ? 0.5 : Points(stroke));
    }

    private (CrystalStaticExpression, CrystalSavedFieldType, string?) ResolvePrintField((string Name, int Pool, int Index) field,
        ushort bandType) {
        switch (field.Pool) {
            case 0:
                Require(bandType == 0x0095 && field.Index < _fields.Count, "Unresolved detail field");
                var detail = _fields[field.Index];
                Require(detail.Name == field.Name, "Conflicting qualified field name");
                return (new CrystalStaticExpression(field.Name, detail.Name), detail.Type, null);
            case 1:
                Require(bandType == 0x0095 && field.Index < _computedFields.Count, "Unresolved calculated field");
                var calculation = _computedFields[field.Index];
                Require(field.Name == "@" + calculation.Name, "Conflicting calculated field name");
                return (calculation.Expression, calculation.Type, null);
            case 2:
                Require(field.Index < _sums.Count && bandType != 0x0095, "Unresolved summary scope");
                var summary = _fields[_sums[field.Index].Field];
                Require(field.Name == "Sum of " + summary.Name, "Conflicting summary field name");
                if (_sums[field.Index].InGroup) {
                    Require(bandType is 0x0097 or 0x0099, "Unresolved group summary scope");
                    return (new CrystalStaticExpression(field.Name, scope => scope.GroupSummary(field.Index)), summary.Type, null);
                }
                return (new CrystalStaticExpression(field.Name, summary.Name, field.Index), summary.Type, null);
            case 3 when field is ("Print Date", 3, 0) && bandType is 0x008d or 0x0091 or 0x0093:
                _requiresPrintDate = true;
                return (new CrystalStaticExpression(field.Name, scope => scope.PrintDate
                    ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", field.Name, "Supply the print date in the report run options.")),
                    CrystalSavedFieldType.DateTime, "d");
            case 3 when field is ("Page Number", 3, 17) && bandType is 0x0091 or 0x0093:
                _requiresPageScope = true;
                return (new CrystalStaticExpression(field.Name, scope => scope.PageNumber), CrystalSavedFieldType.Int32, "0");
            case 4 when field is ("Group #1 Name", 4, 0) && bandType is 0x0097 or 0x0099:
                return (new CrystalStaticExpression(field.Name, scope => scope.GroupKey
                    ?? throw Unsupported("Missing group name")), CrystalSavedFieldType.String, null);
            default:
                throw Unsupported("Unqualified print field or scope");
        }
    }

    private void ReadSectionFormat(CrystalRecordReader records, bool populated, ushort? band, bool areaLevel) {
        var wrapper = records.ReadRecord(0x00ff, Schema);
        var format = wrapper.ReadRecord(0x00fe, Schema);
        if (band is 0x0097 or 0x0099) {
            byte bodySection = areaLevel ? (byte)0 : (byte)1;
            Require(format.Matches([3, 0, band == 0x0097 ? (byte)1 : (byte)0, 0, bodySection,
                0, 1, 0, 1, 0, 0, 0, 0, 0, bodySection, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255,
                0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
                "Unqualified group band properties");
            ReadUnsetReferences(wrapper, 14);
            Require(wrapper.Remaining == 0, "Extra conditional group band properties");
            return;
        }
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

    private int ReadObjectFormat(CrystalRecordReader records) {
        var wrapper = records.ReadRecord(0x00fd, Schema);
        var format = wrapper.ReadRecord(0x00fc, Schema);
        Require(format.ReadUInt16() == 1, "Suppressed object");
        int alignment = format.ReadNarrow();
        Require(alignment is 0 or 1 or 3 && format.ReadNarrow() == 6, "Object alignment");
        Require(format.ReadUInt16() == 1 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0, "Growing object");
        Require(ReadString(format).Length == 0 && ReadString(format).Length == 0
            && format.ReadUInt16() == 0 && ReadString(format).Length == 0, "Object hyperlink, rotation, or style");
        ReadUnsetReferences(wrapper, 14);
        Require(wrapper.Remaining == 0, "Extra conditional object properties");
        return alignment;
    }

    private (ReportLineStyle Top, ReportLineStyle Bottom) ReadHorizontalRules(CrystalRecordReader records) {
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.ReadNarrow() == 0 && border.ReadNarrow() == 0, "Vertical object border");
        int top = border.ReadNarrow();
        int bottom = border.ReadNarrow();
        Require(top is >= 0 and <= 2 && bottom is >= 0 and <= 2, "Unqualified horizontal border");
        for (int i = 0; i < 3; i++) Require(border.ReadUInt16() == 0, "Object shadow or compacted border");
        Require(border.ReadInt32() == 0, "Unqualified border color");
        Require(border.ReadSignedInt32() == -1, "Object background color");
        Require(border.Matches([0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Unqualified border properties");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0, "Extra conditional border properties");
        return ((ReportLineStyle)top, (ReportLineStyle)bottom);
    }

    private (double Size, bool Bold, bool Underline) ReadFont(CrystalRecordReader records) {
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
        Require(font.ReadUInt16() == 0, "Italic text");
        int underline = font.ReadUInt16();
        Require(underline is 0 or 1 && font.ReadUInt16() == 0, "Unqualified text decoration");
        int weight = font.ReadUInt16();
        int size = font.ReadInt32();
        Require(weight is 400 or 700 && size > 0, "Font weight or size");
        records.ReadRecord(0x0102, Schema);
        return (Points(size), weight == 700, underline == 1);
    }

    private string? ReadFieldFormats(CrystalRecordReader records, CrystalSavedFieldType type, string? explicitFormat) {
        Require(type != CrystalSavedFieldType.DateTime || explicitFormat == "d", "Unqualified date or time field");
        records.ReadRecord(0x00ea, Schema);
        var common = records.ReadRecord(0x00f1, Schema);
        var defaultFormat = common.ReadRecord(0x00f0, Schema);
        Require(defaultFormat.ReadUInt16() == 0, "Duplicate-value suppression");
        ReadUnsetReferences(common, 1);
        var currency = records.ReadRecord(0x00f9, Schema);
        var numeric = records.ReadRecord(0x00f9, Schema);
        string? numberFormat = null;
        if (type == CrystalSavedFieldType.Currency) {
            var format = currency.ReadRecord(0x00f8, Schema);
            Require(format.ReadUInt16() == 0 && format.ReadNarrow() == 3 && format.ReadUInt16() == 1
                && format.ReadUInt16() == 1 && format.ReadUInt16() == 2 && format.ReadNarrow() == 9
                && format.ReadNarrow() == 2 && format.ReadUInt16() == 0 && format.ReadNarrow() == 1,
                "Unqualified currency formatting");
            Require(ReadString(format) == "," && ReadString(format) == "." && ReadString(format) == "$",
                "Unqualified currency separators or symbol");
            Require(format.ReadUInt16() == 0 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0
                && ReadString(format) == "<Default Format>", "Unqualified currency signs or zero value");
            ReadUnsetReferences(currency, 14);
            numberFormat = "$#,##0.00;($#,##0.00)";
        } else if (type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Int32) {
            numberFormat = ReadNumberFormat(numeric, isPageNumber: explicitFormat == "0");
        }
        records.ReadRecord(0x00ef, Schema);
        var date = records.ReadRecord(0x00f3, Schema);
        if (explicitFormat == "d") {
            var format = date.ReadRecord(0x00f2, Schema);
            Require(format.Matches([2, 1, 0, 0, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0,
                0, 0, 0, 2, 47, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), "Unqualified print date style");
            ReadUnsetReferences(date, 15);
        }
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
        return explicitFormat ?? numberFormat;
    }

    private string ReadNumberFormat(CrystalRecordReader wrapper, bool isPageNumber) {
        var format = wrapper.ReadRecord(0x00f8, Schema);
        Require(format.ReadUInt16() == 0 && format.ReadNarrow() == 1, "Numeric zero or negative-value layout");
        int grouping = format.ReadUInt16();
        Require(grouping is 0 or 1 && format.ReadUInt16() == 1, "Numeric grouping or leading zero");
        int decimals = format.ReadUInt16();
        int rounding = format.ReadNarrow();
        bool unit = decimals == 0 && rounding == 11;
        Require((isPageNumber ? unit && grouping == 1 : unit || (decimals <= 8 && rounding == 9))
            && format.ReadNarrow() == 0 && format.ReadUInt16() == 0 && format.ReadNarrow() == 0,
            "Numeric rounding or currency symbol");
        Require(ReadString(format) == "," && ReadString(format) == ".", "Numeric separators");
        string inactiveSymbol = ReadString(format);
        Require(!isPageNumber || inactiveSymbol.Length == 0, "Page number currency symbol");
        Require(format.ReadUInt16() == 0 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0
            && ReadString(format) == "<Default Format>", "Clipped, signed, or custom zero values");
        ReadUnsetReferences(wrapper, 14);
        return (grouping == 1 ? "N" : "F") + decimals.ToString(CultureInfo.InvariantCulture);
    }
}
