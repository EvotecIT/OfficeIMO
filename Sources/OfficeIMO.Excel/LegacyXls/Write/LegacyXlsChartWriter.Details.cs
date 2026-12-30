using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsChartWriter {
        private readonly List<Extra> _extras = new();

        /// <summary>A trendline, or the error bars on one side. The format holds each as a series that belongs to another.</summary>
        /// <param name="Node">The trendline or error bars.</param>
        /// <param name="Parent">The series it belongs to.</param>
        /// <param name="Direction">For error bars: 1 right, 2 left, 3 up, 4 down. For a trendline: 0.</param>
        /// <param name="Amounts">The own amounts of error bars.</param>
        private sealed record Extra(OfficeXmlNode Node, int Parent, int Direction, Reference? Amounts);

        private void ReadExtras(int sheetIndex) {
            for (int index = 0; index < _series.Count; index++) {
                foreach (OfficeXmlNode trendline in _series[index].Node.Children(C, "trendline")) Add(new Extra(trendline, index, 0, null));
                foreach (OfficeXmlNode bars in _series[index].Node.Children(C, "errBars")) {
                    string? sides = bars.ChildVal(C, "errBarType");
                    int first = bars.ChildVal(C, "errDir") == "x" ? 1 : 3;
                    foreach (bool plus in new[] { true, false }) {
                        if (sides == (plus ? "minus" : "plus")) continue;
                        Reference? amounts = null;
                        if (bars.ChildVal(C, "errValType") == "cust") {
                            amounts = ReadAmounts(bars.Child(C, plus ? "plus" : "minus"), sheetIndex);
                            if (amounts == null) continue;
                        }
                        Add(new Extra(bars, index, plus ? first : first + 1, amounts));
                    }
                }
            }

            void Add(Extra extra) {
                if (_series.Count + _extras.Count < MaximumSeries && extra.Parent < MaximumSeries - 1) _extras.Add(extra);
                else Lose($"trendlines and error bars after the first {MaximumSeries} series, trendlines and error bars");
            }
        }

        // Amounts are cells, or numbers of the chart itself.
        private Reference? ReadAmounts(OfficeXmlNode data, int sheetIndex) {
            if (data.Child(C, "numLit").IsNone && TryReadReference(data, sheetIndex, out Reference? reference)) return reference;
            OfficeXmlNode numbers = data.Child(C, "numLit");
            if (numbers.IsNone) {
                numbers = data.Child(C, "numRef").Child(C, "numCache");
                Lose("reference of error bar amounts, which keep the current numbers");
            }
            int count = (int)Math.Min(numbers.Child(C, "ptCount").UInt32Val() ?? 0U, MaximumPoints);
            return count == 0 ? null : new Reference(Array.Empty<byte>(), count, numbers, IsText: false);
        }

        private void WriteExtra(Extra extra, int index) {
            bool isTrendline = extra.Direction == 0;
            Reference? cells = extra.Amounts is { Tokens.Length: > 0 } ? extra.Amounts : null;
            string? name = isTrendline ? extra.Node.ChildText(C, "name") : null;
            int count = isTrendline ? 2 : extra.Amounts?.Count ?? _series[extra.Parent].Values.Count;
            WriteRecord(0x1003, 1, 1, count, count, 1, 0);
            Begin();
            WriteDataSource(0, null, isText: !string.IsNullOrEmpty(name));
            if (!string.IsNullOrEmpty(name)) WriteRecord(0x100d, BuildText(name!));
            WriteDataSource(1, cells, isText: true);
            WriteDataSource(2, null, isText: true);
            WriteDataSource(3, null, isText: true);
            EnterBlock(SeriesBlock, 0, index);
            WriteRecord(0x1006, 0xffff, index, 0, 0);
            Begin();
            Line line = ReadLine(extra.Node.Child(C, "spPr"), Dark);
            byte[] lineRecord = WriteLine(line);
            WriteAutomaticArea();
            WriteRecord(0x100b, 0);
            WriteRecord(0x1009, 0, 0, 0, 0, 0, 0, 0x4d, 0x4d, 60, 0);
            EnterBlock(DataFormatBlock, index, 0xffff);
            WriteExactLine(0, line, lineRecord);
            LeaveBlock();
            End();
            WriteRecord(0x104a, extra.Parent + 1);
            if (isTrendline) WriteTrendline(extra.Node);
            else WriteErrorBars(extra);
            LeaveBlock();
            End();
        }

        private void WriteTrendline(OfficeXmlNode node) {
            string? kind = node.ChildVal(C, "trendlineType");
            bool isAverage = kind == "movingAvg";
            using var stream = new MemoryStream();
            // A straight line is a polynomial of the first order.
            stream.WriteByte(kind switch { "exp" => 1, "log" => 2, "power" => 3, "movingAvg" => 4, _ => 0 });
            stream.WriteByte((byte)Math.Max(1, Math.Min(isAverage ? node.Child(C, "period").Int32Val() ?? 2 : kind == "poly" ? node.Child(C, "order").Int32Val() ?? 2 : 1, 255)));
            // Not a number stands for no intercept.
            WriteDouble(stream, node.Child(C, "intercept").DoubleVal() is double intercept ? intercept : BitConverter.Int64BitsToDouble(unchecked((long)0xffff0100ffffffffUL)));
            stream.WriteByte(Shows("dispEq"));
            stream.WriteByte(Shows("dispRSqr"));
            WriteDouble(stream, node.Child(C, "forward").DoubleVal() ?? 0d);
            WriteDouble(stream, node.Child(C, "backward").DoubleVal() ?? 0d);
            WriteRecord(0x104b, stream.ToArray());
            OfficeXmlNode label = node.Child(C, "trendlineLbl");
            if (label.Child(C, "layout").Child(C, "manualLayout").FirstChild.Exists) Lose("own place of trendline labels");

            byte Shows(string name) => (byte)(ShowsInLabel(node, name) ? 1 : 0);
        }

        // Excel shows the equation and R-squared when the file doesn't mention them.
        private static bool ShowsInLabel(OfficeXmlNode trendline, string name) => trendline.ChildVal(C, "trendlineType") != "movingAvg"
            && (trendline.Child(C, name) is var shows && shows.IsNone || shows.BoolVal() != false);

        // Excel hides the equation and R-squared of a trendline that has no text for them.
        private void WriteTrendlineLabel(Extra extra, int index) {
            if (extra.Direction != 0 || !ShowsInLabel(extra.Node, "dispEq") && !ShowsInLabel(extra.Node, "dispRSqr")) return;
            OfficeXmlNode label = extra.Node.Child(C, "trendlineLbl"), format = label.Child(C, "numFmt");
            string? text = ReadTitleText(label);
            WriteText(ReadTextStyle(label, TextKind.Label), (4, index, 0xffff), text, label.Child(C, "spPr"), 0x4000 | (text == null ? 0x10 : 0),
                numberFormat: format.Exists && format.BooleanAttribute("sourceLinked") != true ? FindNumberFormat(format) : null);
        }

        private void WriteErrorBars(Extra extra) {
            using var stream = new MemoryStream();
            stream.WriteByte((byte)extra.Direction);
            stream.WriteByte(extra.Node.ChildVal(C, "errValType") switch { "percentage" => 1, "stdDev" => 3, "cust" => 4, "stdErr" => 5, _ => 2 });
            stream.WriteByte((byte)(extra.Node.Child(C, "noEndCap").BoolVal() == true ? 0 : 1));
            stream.WriteByte(1);
            WriteDouble(stream, extra.Node.Child(C, "val").DoubleVal() ?? 0d);
            WriteUInt16(stream, checked((ushort)(extra.Amounts?.Count ?? 1)));
            WriteRecord(0x105b, stream.ToArray());
        }

        /// <summary>Writes the numbers listed under the chart, which are laid out like a legend.</summary>
        private void WriteDataTable() {
            OfficeXmlNode table = _plot.Child(C, "dTable");
            if (table.IsNone) return;
            int flags = 0, bit = 1;
            foreach (string part in new[] { "showHorzBorder", "showVertBorder", "showOutline", "showKeys" }) {
                if (table.Child(C, part) is var shows && shows.Exists && shows.BoolVal() != false) flags |= bit;
                bit <<= 1;
            }
            (int x, int y, int width, int height) = EstimatePlotArea();
            WriteRecord(0x1063, flags);
            Begin();
            EnterBlock(DataTableBlock);
            using (var place = new MemoryStream()) {
                foreach (int value in new[] { x, y + height * 7 / 8, width, height / 8 }) WriteUInt32(place, (uint)value);
                place.WriteByte(7);
                place.WriteByte(1);
                WriteUInt16(place, 0x003f);
                WriteRecord(0x1015, place.ToArray());
            }
            Begin();
            WritePosition(3, 2, 0, 0, 0, 0);
            WriteText(ReadTextStyle(table.Child(C, "txPr"), TextKind.Label), link: null);
            EnterBlock(LegendBlock);
            WriteFrame(table.Child(C, "spPr"), sizesItself: true, defaultFill: null, defaultLine: AutomaticLine, number: 0);
            LeaveBlock();
            End();
            LeaveBlock();
            End();
        }

        // The labels of single points are texts of their own, before the one for all points.
        private void WritePointLabels(Series series, int index) {
            OfficeXmlNode all = LabelsOf(series.Node);
            int written = 0;
            foreach (OfficeXmlNode label in all.Children(C, "dLbl")) {
                if (label.Child(C, "idx").UInt32Val() is not uint point || point >= series.Values.Count) continue;
                if (written++ >= MaximumFormattedPoints) {
                    Lose($"labels of single points after the first {MaximumFormattedPoints:N0}");
                    return;
                }
                if (label.Child(C, "layout").Child(C, "manualLayout").FirstChild.Exists) Lose("own position of data labels");
                WriteLabel(series, label, all, index, (int)point);
            }
        }

        private void WriteDateRange(OfficeXmlNode axis, OfficeXmlNode valueAxis) {
            OfficeXmlNode scaling = axis.Child(C, "scaling");
            string? unit = axis.ChildVal(C, "baseTimeUnit");
            double? minimum = Limit(scaling.Child(C, "min").DoubleVal()), maximum = Limit(scaling.Child(C, "max").DoubleVal()), crossing = Limit(valueAxis.Child(C, "crossesAt").DoubleVal());
            int major = Interval("majorUnit"), minor = Interval("minorUnit");
            int flags = 0x10 | (minimum == null ? 1 : 0) | (maximum == null ? 2 : 0) | (major == 0 ? 4 : 0) | (minor == 0 ? 8 : 0) | (unit == null ? 0x20 : 0)
                | (crossing == null ? 0x40 : 0) | (axis.Child(C, "auto") is var auto && auto.Exists && auto.BoolVal() != false ? 0x80 : 0);
            WriteCategoryCrossing(axis, valueAxis, crossing == null ? 1d : crossing.Value - (minimum ?? crossing.Value) + 1d);
            WriteRecord(0x1062, (int)(minimum ?? 0d), (int)(maximum ?? 0d), Math.Max(1, major), Unit(axis.ChildVal(C, "majorTimeUnit")), Math.Max(1, minor),
                Unit(axis.ChildVal(C, "minorTimeUnit")), Unit(unit), (int)(crossing ?? 0d), flags);

            int Interval(string name) => axis.Child(C, name).DoubleVal() is double value && value > 0d ? (int)Math.Max(1d, Math.Min(Math.Round(value), ushort.MaxValue)) : 0;

            // The format counts limits in the units of the axis.
            double? Limit(double? date) {
                if (date == null) return null;
                if (unit is null or "days" && date is >= 0d and <= ushort.MaxValue) return Math.Floor(date.Value);
                Lose("limits of a date axis that counts months or years");
                return null;
            }

            static int Unit(string? name) => name switch { "months" => 1, "years" => 2, _ => 0 };
        }

        private static void WriteDouble(Stream stream, double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
