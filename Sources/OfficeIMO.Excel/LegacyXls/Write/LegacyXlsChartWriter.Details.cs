using OfficeIMO.Core.Internal.OpenXml;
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
            if (data.Child(C, "numLit").IsNone && TryReadReference(data, sheetIndex, out Reference? reference)) {
                if (reference == null || reference.Count <= MaximumPoints) return reference;
                Lose($"error bar amounts from more than {MaximumPoints:N0} cells");
                return null;
            }
            OfficeXmlNode numbers = data.Child(C, "numLit");
            if (numbers.IsNone) {
                numbers = data.Child(C, "numRef").Child(C, "numCache");
                Lose("reference of error bar amounts, which keep the current numbers");
            }
            // The number of points may be left out.
            uint points = numbers.Child(C, "ptCount").UInt32Val()
                ?? numbers.Children(C, "pt").ToList().Select(point => OfficeXmlViewValues.ParseUInt32(point.Attribute("idx")) is uint place && place < MaximumPoints ? place + 1U : 0U).DefaultIfEmpty(0U).Max();
            int count = (int)Math.Min(points, MaximumPoints);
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
            if (isTrendline) {
                WriteTrendline(extra.Node);
                OfficeXmlNode series = _series[extra.Parent].Node;
                OfficeOpenXmlChartLegendEntries entries = _legendEntries ??= OfficeOpenXmlChartLegendEntries.Read(_chart);
                if (!entries.ListsPoints && entries.HidesTrendline(series, series.Children(C, "trendline").ToList().IndexOf(extra.Node))) WriteRecord(0x1043, 0xffff, 1);
            } else WriteErrorBars(extra);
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
            stream.WriteByte((byte)(IsOn(extra.Node.Child(C, "noEndCap")) ? 0 : 1));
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

        // Excel stores automatic units as if they were chosen, and names the ones it chooses itself in a later record. It takes the flags
        // that stand for automatic units in the format for chosen ones. Returns that later record, which follows the lines of the axis.
        private byte[]? WriteDateRange(Group group) {
            OfficeXmlNode axis = group.CategoryAxis, valueAxis = group.ValueAxis, scaling = axis.Child(C, "scaling");
            string? named = axis.ChildVal(C, "baseTimeUnit");
            bool uses1904 = _document.DateSystem == ExcelDateSystem.NineteenFour;
            Reference? dates = _series.FirstOrDefault(series => _groups[series.Group].IsSecondary == group.IsSecondary && series.Categories != null)?.Categories;
            int unit = named != null ? Unit(named) : dates == null ? 0 : (int)(OfficeChartDrawingRenderer.DateSlots.Create(new OfficeChartDateAxis(null, null, null, null),
                dates.Cache.Children(C, "pt").ToList().Select(point => point.ChildText(C, "v") ?? string.Empty).ToArray(), uses1904)?.BaseUnit ?? OfficeChartDateUnit.Days);
            double? minimum = Limit(scaling.Child(C, "min").DoubleVal()), maximum = Limit(scaling.Child(C, "max").DoubleVal()), crossing = Limit(valueAxis.Child(C, "crossesAt").DoubleVal());
            if (minimum != null && minimum == maximum) {
                Lose("limits of a date axis within one of its units");
                minimum = maximum = null;
            }
            int major = Interval("majorUnit"), minor = Interval("minorUnit");
            int majorUnit = major == 0 || axis.Child(C, "majorTimeUnit").IsNone ? unit : Unit(axis.ChildVal(C, "majorTimeUnit")), minorUnit = minor == 0 || axis.Child(C, "minorTimeUnit").IsNone ? unit : Unit(axis.ChildVal(C, "minorTimeUnit"));
            int flags = 0x10 | (minimum == null ? 1 : 0) | (maximum == null ? 2 : 0)
                | (crossing == null ? 0x40 : 0) | (axis.Child(C, "auto") is var auto && auto.Exists && auto.BoolVal() != false ? 0x80 : 0);
            WriteCategoryCrossing(axis, valueAxis, crossing == null ? 1d : crossing.Value - (minimum ?? crossing.Value) + 1d);
            WriteRecord(0x1062, (int)(minimum ?? 0d), (int)(maximum ?? 0d), Math.Max(1, major), majorUnit, Math.Max(1, minor), minorUnit, unit, (int)(crossing ?? 0d), flags);

            using var chain = new MemoryStream();
            if (major == 0) AddNumber(0x53);
            if (minor == 0) AddNumber(0x54);
            if (named == null) AddUnit(0x5f, unit);
            // The labels follow the cells, which Excel says here as well.
            if (chain.Length > 0 && dates != null && OfficeOpenXmlChartSourceFormats.FollowsCells(axis) && FindDateFormat(dates) is { Length: <= MaximumTextLength } format) {
                WriteRecord(0x104e, _resources.Styles.GetOrAddNumberFormatId(format));
                WriteUInt16(chain, 0x05);
                WriteUInt16(chain, 0x64);
                WriteUInt32(chain, (uint)format.Length);
                byte[] characters = System.Text.Encoding.Unicode.GetBytes(format);
                chain.Write(characters, 0, characters.Length);
            }
            if (major == 0) AddUnit(0x6a, unit);
            if (minor == 0) AddUnit(0x6b, unit);
            if (chain.Length == 0) return null;
            return BuildTokens(0x04, chain);

            void AddNumber(ushort tag) => WriteNumberToken(chain, tag, 1d);

            void AddUnit(ushort tag, int value) {
                WriteUInt16(chain, 0x06);
                WriteUInt16(chain, tag);
                WriteUInt16(chain, (ushort)(0x60 + value));
            }

            int Interval(string name) => axis.Child(C, name).DoubleVal() is double value && value > 0d ? (int)Math.Max(1d, Math.Min(Math.Round(value), ushort.MaxValue)) : 0;

            // The format counts limits in the units of the axis, and months from the first one of the workbook's date system.
            double? Limit(double? date) {
                if (date == null) return null;
                if (unit == 0 && date is >= 0d and <= ushort.MaxValue) return Math.Floor(date.Value);
                double serial = date.Value + (uses1904 ? 1462d : 0d);
                if (unit == 1 && serial is >= 61d and <= 2958465d && DateTime.FromOADate(serial) is var day
                    && (day.Year - (uses1904 ? 1904 : 1900)) * 12 + day.Month - 1 is var months and >= 0 and <= ushort.MaxValue) return months;
                Lose(unit == 2 ? "limits of a date axis that counts years" : "limits of a date axis beyond the dates that the format can count");
                return null;
            }

            static int Unit(string? name) => name switch { "months" => 1, "years" => 2, _ => 0 };
        }

        /// <summary>Builds the record that adds named settings to a part of the chart, for the programs that know them.</summary>
        private static byte[] BuildTokens(ushort part, MemoryStream chain) {
            using var record = new MemoryStream();
            WriteUInt16(record, 0x089e);
            record.Write(new byte[10], 0, 10);
            WriteUInt32(record, (uint)chain.Length + 4);
            WriteUInt16(record, 0);
            WriteUInt16(record, part);
            return Combine(record.ToArray(), chain.ToArray(), new byte[4]);
        }

        private static void WriteNumberToken(MemoryStream chain, ushort tag, double value) {
            WriteUInt16(chain, 0x03);
            WriteUInt16(chain, tag);
            WriteUInt32(chain, 0);
            WriteDouble(chain, value);
        }

        // The format of the first cell, when it shows a date.
        private string? FindDateFormat(Reference dates) {
            string? formula = dates.Cache.Parent.ChildText(C, "f");
            if (!ExcelChartUtils.TryParseSheetQualifiedRange(formula, out string sheetName, out string range) || !ExcelReference.TryParse(range, out ExcelReference? cells) || cells == null) return null;
            try {
                string? format = _document[sheetName].GetCellStyle(cells.Start.Row, cells.Start.Column).NumberFormatCode;
                return OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.HasCalendarDate(format) ? format : null;
            } catch (ArgumentException) {
                return null;
            }
        }

        private static void WriteDouble(Stream stream, double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
