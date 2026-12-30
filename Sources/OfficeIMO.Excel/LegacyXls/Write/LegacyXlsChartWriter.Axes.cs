using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsChartWriter {
        private void WriteAxes(Group group, bool isSecondary) {
            OfficeXmlNode categories = group.CategoryAxis, values = group.ValueAxis;
            bool hasTwoValueAxes = group.IsXY;
            WriteAxisStart(0);
            byte[]? automaticUnits = null;
            if (hasTwoValueAxes) WriteValueRange(categories, crossingAxis: values);
            else if (categories.LocalName == "dateAx") automaticUnits = WriteDateRange(group);
            else WriteCategoryRange(categories, values);
            WriteAxisAppearance(categories, hasTwoValueAxes ? 3 : 0, automaticUnits, group.IsSolid);
            End();
            WriteAxisStart(1);
            WriteValueRange(values, crossingAxis: categories);
            WriteAxisAppearance(values, 1, hasWalls: group.IsSolid);
            End();
            if (HasSeriesAxis(group)) WriteSeriesAxis(group);

            WriteAxisTitle(values, linkedObject: 2);
            WriteAxisTitle(categories, linkedObject: 3);
            if (HasSeriesAxis(group)) WriteAxisTitle(group.SeriesAxis, linkedObject: 7);
            if (isSecondary) return;
            if (group.IsSolid) {
                // The walls take the place of the plot area.
                OfficeXmlNode look = _plot.Child(C, "spPr");
                if (ReadFill(look, null) != null || ReadLine(look, null).Color != null) Lose("fill and border behind a 3-D plot area");
                return;
            }
            WriteRecord(0x1035);
            WriteFrame(_plot.Child(C, "spPr"), sizesItself: true, defaultFill: White, defaultLine: null, number: 1);
        }

        private void WriteAxisStart(int kind) {
            WriteRecord(0x101d, kind, 0, 0, 0, 0, 0, 0, 0, 0);
            Begin();
        }

        private static bool IsReversed(OfficeXmlNode axis) => axis.Child(C, "scaling").ChildVal(C, "orientation") == "maxMin";

        private void WriteCategoryRange(OfficeXmlNode axis, OfficeXmlNode valueAxis) {
            WriteCategoryCrossing(axis, valueAxis, valueAxis.Child(C, "crossesAt").DoubleVal() ?? 1d);
            bool detectsDates = axis.Child(C, "auto") is var auto && auto.Exists && auto.BoolVal() != false;
            WriteRecord(0x1062, 0, 0, 1, 0, 1, 0, 0, 0, detectsDates ? 0x00ef : 0x006f);
        }

        // Where the value axis crosses the categories is a property of this axis, and the other way round.
        private void WriteCategoryCrossing(OfficeXmlNode axis, OfficeXmlNode valueAxis, double crossing) {
            if ((axis.Child(C, "lblOffset").Int32Val() ?? 100) != 100) Lose("distance of labels from the axis");
            int flags = (valueAxis.ChildVal(C, "crossBetween") != "midCat" ? 1 : 0) | (valueAxis.ChildVal(C, "crosses") == "max" ? 2 : 0) | (IsReversed(axis) ? 4 : 0);
            WriteRecord(0x1020, (int)Math.Max(1d, Math.Min(Math.Round(crossing), 31999d)), ReadInterval(axis, "tickLblSkip"), ReadInterval(axis, "tickMarkSkip"), flags);
        }

        private static int ReadInterval(OfficeXmlNode axis, string name) => Math.Max(1, Math.Min(axis.Child(C, name).Int32Val() ?? 1, 31999));

        private void WriteValueRange(OfficeXmlNode axis, OfficeXmlNode crossingAxis) {
            OfficeXmlNode scaling = axis.Child(C, "scaling");
            if (axis.Child(C, "dispUnits").Exists) Lose("display units");
            double? crossing = crossingAxis.Child(C, "crossesAt").DoubleVal();
            string? crosses = crossingAxis.ChildVal(C, "crosses");
            if (crosses == "min") Lose("axis that crosses at the smallest value");
            // A logarithmic axis stores the power of ten of each of its numbers.
            double? logarithm = scaling.Child(C, "logBase").DoubleVal();
            if (logarithm is not (null or 10d)) Lose("base of a logarithmic axis, which becomes 10");
            int flags = 0x0100 | (logarithm != null ? 0x20 : 0), bit = 1;
            using var range = new MemoryStream();
            foreach (double? stated in new[] { scaling.Child(C, "min").DoubleVal(), scaling.Child(C, "max").DoubleVal(),
                         axis.Child(C, "majorUnit").DoubleVal(), axis.Child(C, "minorUnit").DoubleVal(), crossing }) {
                double? value = logarithm == null || stated == null ? stated : stated > 0d ? Math.Log10(stated.Value) : null;
                if (value == null) flags |= bit;
                byte[] bytes = BitConverter.GetBytes(value ?? 0d);
                range.Write(bytes, 0, bytes.Length);
                bit <<= 1;
            }
            if (IsReversed(axis)) flags |= 0x40;
            if (crosses == "max") flags |= 0x80;
            WriteUInt16(range, (ushort)flags);
            WriteRecord(0x101f, range.ToArray());
        }

        private void WriteAxisAppearance(OfficeXmlNode axis, int number, byte[]? automaticUnits = null, bool hasWalls = false) {
            // An axis that the chart needs but doesn't have is hidden.
            bool isDeleted = axis.IsNone || axis.Child(C, "delete") is var delete && delete.Exists && delete.BoolVal() != false;
            OfficeXmlNode format = axis.Child(C, "numFmt");
            if (format.Exists && format.BooleanAttribute("sourceLinked") != true) WriteRecord(0x104e, FindNumberFormat(format));

            TextStyle style = ReadTextStyle(axis.Child(C, "txPr"), TextKind.Label);
            using (var tick = new MemoryStream()) {
                tick.WriteByte(isDeleted ? (byte)0 : TickMark(axis.Child(C, "majorTickMark")));
                tick.WriteByte(isDeleted ? (byte)0 : TickMark(axis.Child(C, "minorTickMark")));
                tick.WriteByte(isDeleted ? (byte)0 : axis.ChildVal(C, "tickLblPos") switch { "none" => (byte)0, "low" => (byte)1, "high" => (byte)2, _ => (byte)3 });
                tick.WriteByte(1);
                WriteUInt32(tick, style.Color.Rgb);
                tick.Write(new byte[16], 0, 16);
                WriteUInt16(tick, (ushort)(style.Rotation == null ? 0x20 : 0));
                WriteUInt16(tick, style.Color.Index);
                WriteUInt16(tick, style.Rotation ?? 0);
                WriteRecord(0x101e, tick.ToArray());
            }
            WriteRecord(0x1026, style.Font);
            WriteRecord(0x1021, 0);
            Line line = isDeleted ? new Line(null, 5, -1) : ReadLine(axis.Child(C, "spPr"), AutomaticLine);
            // Without this flag Excel removes the axis, not just its line.
            var lines = new List<(int Kind, Line Line, byte[] Record, byte[]? Area)> { (0, line, WriteLine(line, flags: isDeleted ? 0 : 4), null) };
            for (int kind = 1; !isDeleted && kind <= 2; kind++) {
                OfficeXmlNode gridlines = axis.Child(C, kind == 1 ? "majorGridlines" : "minorGridlines");
                if (gridlines.IsNone) continue;
                WriteRecord(0x1021, kind);
                line = ReadLine(gridlines.Child(C, "spPr"), AutomaticLine);
                lines.Add((kind, line, WriteLine(line), null));
            }
            if (hasWalls) WriteWalls(isFloor: number == 1, lines);
            EnterBlock(AxisBlock, 0, number);
            foreach ((int kind, Line exact, byte[] record, byte[]? area) in lines) WriteExactLine(kind, exact, record, area);
            if (automaticUnits != null) {
                OpenBlocks();
                WriteRecord(0x089e, automaticUnits);
            }
            LeaveBlock();
        }

        private static byte TickMark(OfficeXmlNode mark) => mark.IsNone ? (byte)0 : mark.Val() switch { "none" => (byte)0, "in" => (byte)1, "out" => (byte)2, _ => (byte)3 };

        private int FindNumberFormat(OfficeXmlNode format) => _resources.Styles.GetOrAddNumberFormatId(format.Attribute("formatCode") ?? "General");

        private void WriteAxisTitle(OfficeXmlNode axis, int linkedObject) {
            OfficeXmlNode title = axis.Child(C, "title");
            if (title.IsNone || axis.Child(C, "delete") is var delete && delete.Exists && delete.BoolVal() != false) return;
            if (title.Child(C, "layout").Child(C, "manualLayout").FirstChild.Exists) Lose("own position of its title, legend or plot area");
            string? text = ReadTitleText(title) ?? (title.Child(C, "tx").IsNone ? "Axis Title" : null);
            if (text == null) return;
            TextStyle style = ReadTextStyle(title, TextKind.AxisTitle);
            if (style.Rotation == null && axis.LocalName != "serAx" && axis.ChildVal(C, "axPos") is "l" or "r") style = style with { Rotation = 90 };
            WriteText(style, (linkedObject, 0, 0), text, title.Child(C, "spPr"));
        }
    }
}
