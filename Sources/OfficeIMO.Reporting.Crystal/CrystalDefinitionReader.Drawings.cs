namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private CrystalLayoutReader.DrawingAnchor? _drawing;
    private bool _fitToBox;

    private void StartDrawing(CrystalReportObject item, CrystalRecordReader geometry, CrystalRecordReader drawing,
        CrystalRecordReader source) {
        bool line = item.Kind == CrystalObjectKind.Line;
        bool vertical = line && item is { WidthTwips: 0, HeightTwips: > 0 };
        bool legacy = _major == 10 && (line || _section?.Kind == CrystalSectionKind.PageHeader);
        CrystalLayoutReader.ReadDrawingTail(geometry, geometry.Remaining == 13 && (vertical || legacy));
        var anchor = CrystalLayoutReader.ReadDrawingAnchor(drawing, source);
        bool headerRule = line && !vertical && _major == 14 && prefix.Length == 0 && _section?.Kind == CrystalSectionKind.PageHeader;
        if (anchor.Placement != 0 && !(headerRule && anchor.Placement == 1)) throw new NotSupportedException();
        if (line) {
            if (vertical ? anchor.Options != 0 : anchor.Options != 1 || item.HeightTwips != 0 || item.WidthTwips <= 0)
                throw new NotSupportedException();
        } else if (anchor.Options is not (1 or 0xffff) || item.HeightTwips <= 0 || item.WidthTwips <= 0) {
            throw new NotSupportedException();
        }
        _drawing = anchor;
    }

    private bool ReadDrawingPart(CrystalReportObject item, CrystalRecordReader record, ushort tag, int offset) {
        if (_drawing is not { } anchor || item.Drawing.HasValue) return false;
        if (item.LeftTwips is null) {
            if (tag != 0x00be) return false;
            ReadPosition(item, record);
            return anchor.Right - item.LeftTwips == item.WidthTwips && (item.HeightTwips != 0 || anchor.Bottom == item.TopTwips);
        }
        if (item.Suppressed is null) {
            if (tag != 0x00fd) return false;
            ReadFormat(item, record, offset);
            return true;
        }
        if (tag != 0x00ed) return false;
        var border = record.ReadRecord(0x00ec, Schema);
        if (record.Remaining != 11 * 8) return false;
        ReadConditions(record, 11, _objectConditions, static _ => null);
        if (item.Kind == CrystalObjectKind.Line) {
            bool vertical = item.WidthTwips == 0;
            bool footer = _major == 14 && _section?.Kind == CrystalSectionKind.ReportFooter;
            var line = CrystalLayoutReader.ReadLineStroke(border, vertical, footer, _major == 14);
            if (vertical && line.Stroke == 0) return false;
            item.Drawing = (anchor.EndSection, anchor.Right, anchor.Bottom, line.Stroke, line.Dotted ? "Dot" : "Solid", line.Color, 0);
        } else {
            var box = CrystalLayoutReader.ReadBoxPaint(border);
            bool transparent = box.Outlined && !_fitToBox && box.Fill == -1;
            if (!transparent && (uint)box.Fill >> 24 != (_fitToBox ? 0xffu : 0u)) return false;
            if (box.Outlined && box.Stroke == 0) return false;
            item.BackgroundRgb = transparent ? null : CrystalLayoutReader.ToRgb(box.Fill & 0xffffff);
            item.Drawing = (anchor.EndSection, anchor.Right, anchor.Bottom, box.Stroke, box.Outlined ? "Solid" : "None",
                box.Outlined ? box.Color : null, box.Radius);
        }
        item.DrawingPlacement = (anchor.Placement == 1, anchor.Options == 0xffff, _fitToBox);
        return true;
    }
}
