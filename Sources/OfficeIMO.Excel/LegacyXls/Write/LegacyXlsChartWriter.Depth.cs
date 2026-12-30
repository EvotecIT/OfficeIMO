using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // 3-D charts: their view, walls, floor, bar shapes and the axis of their series. Also the bands of surfaces and the second plot of split pies.
    internal sealed partial class LegacyXlsChartWriter {
        private const int MaximumBands = 255;

        /// <summary>Writes the view of a 3-D chart.</summary>
        /// <returns>What the record of the view has no room for, as named settings.</returns>
        private MemoryStream? WriteView(Group group) {
            OfficeChartThreeD? view = OfficeOpenXmlChartThreeD.Read(_plot, _scheme);
            if (view == null) return null;
            bool isPie = group.Kind == "pieChart", isHorizontal = IsHorizontal(group);
            var more = new MemoryStream();
            int elevation = Keep(view.Elevation, isPie ? 0 : -90, 90), rotation = Keep(view.Rotation, 0, 360);
            int perspective = Keep(view.Perspective, 0, 199);
            if (isHorizontal) {
                // Bars that lie down can't be turned as far as the others. Newer programs find the angles beyond that by name.
                WriteUInt16(more, 0x02);
                WriteUInt16(more, 0x50);
                WriteUInt16(more, (ushort)(view.RightAngles ? 0 : 1));
                if (rotation > 44) AddNumber(0x4f, rotation);
                if (elevation is < 0 or > 44) AddNumber(0x4e, elevation);
                rotation = Math.Min(rotation, 44);
                elevation = Math.Max(0, Math.Min(elevation, 44));
            } else if (isPie && !view.RightAngles) {
                AddNumber(0x4d, perspective);
            }
            double height = view.HeightPercent ?? (isPie ? 100d : EstimateHeight(group, view.SeriesAlongDepth));
            if (!isPie && view.HeightPercent == null) WriteNumberToken(more, 0x65, height);
            // For bars that lie down at right angles the named height alone says that it is automatic.
            bool flagsHeight = view.HeightPercent == null && !(isHorizontal && view.RightAngles);
            int flags = isPie ? 0 : 0x10 | (view.RightAngles ? 0 : 1) | (group.Kind == "barChart" && !view.SeriesAlongDepth ? 2 : 0) | (flagsHeight ? 4 : 0);
            WriteRecord(0x103a, rotation, elevation, perspective, (int)Math.Round(height), (int)Math.Round(view.DepthPercent), (int)Math.Round(view.GapDepthPercent), flags);
            return more;

            int Keep(double value, int from, int to) {
                int angle = (int)Math.Round(value), kept = Math.Max(from, Math.Min(angle, to));
                if (kept != angle) Lose("angles of a 3-D view beyond those of the format");
                return kept;
            }

            void AddNumber(ushort tag, int value) {
                WriteUInt16(more, 0x04);
                WriteUInt16(more, tag);
                WriteUInt32(more, unchecked((uint)value));
            }
        }

        // Excel takes a stored height as it is, even one that it chose itself, so an automatic one has to fill the plot area:
        // 0.9 of the area is inside the labels, and series behind each other need half of that and more the deeper they stand.
        private double EstimateHeight(Group group, bool isBehind) {
            (_, _, int width, int height) = EstimatePlotArea();
            // The title of the series axis stands beside the plot.
            double share = 0.9d * height * _height / (width * _width * (group.SeriesAxis.Child(C, "title").Exists ? 0.85d : 1d));
            if (IsHorizontal(group)) share = 1d / share;
            if (isBehind) {
                Series[] members = _series.Where(series => _groups[series.Group] == group).ToArray();
                int rows = members.Length, columns = Math.Max(1, members[0].Values.Count);
                share *= 0.53d * (1d + (rows - Math.Abs(rows - columns) % 2d) / columns);
            }
            return Math.Round(Math.Max(5d, Math.Min(share * 100d, 500d)));
        }

        /// <summary>Whether the series stand behind each other, along an axis of their own.</summary>
        private static bool HasSeriesAxis(Group group) => group.IsSolid && (group.Kind == "surfaceChart"
            || group.Kind != "pieChart" && !IsHorizontal(group) && group.Node.ChildVal(C, "grouping") is var grouping
                && (grouping == "standard" || grouping == null && group.Kind != "barChart"));

        private void WriteSeriesAxis(Group group) {
            OfficeXmlNode axis = group.SeriesAxis;
            WriteAxisStart(2);
            WriteRecord(0x1020, 0, ReadInterval(axis, "tickLblSkip"), ReadInterval(axis, "tickMarkSkip"), 1 | (IsReversed(axis) ? 4 : 0));
            WriteAxisAppearance(axis, 2);
            End();
        }

        /// <summary>Writes the walls with the category axis, or the floor with the value axis.</summary>
        private void WriteWalls(bool isFloor, List<(int Kind, Line Line, byte[] Record, byte[]? Area)> lines) {
            OfficeXmlNode side = _chart.Child(C, isFloor ? "floor" : "sideWall"), back = isFloor ? default : _chart.Child(C, "backWall");
            OfficeXmlNode wall = side.Exists ? side : back;
            if (side.Exists && back.Exists && side.Child(C, "spPr").OuterXmlText() != back.Child(C, "spPr").OuterXmlText()) Lose("different looks of the side and back wall");
            if (new[] { side, back }.Any(item => item.Child(C, "thickness").Val() is string thickness && thickness.TrimEnd('%') != "0")) Lose("thickness of walls and floor");
            WriteRecord(0x1021, 3);
            Line line = ReadLine(wall.Child(C, "spPr"), isFloor ? AutomaticLine : null);
            byte[] record = WriteLine(line);
            lines.Add((3, line, record, WriteArea(ReadFill(wall.Child(C, "spPr"), null))));
        }

        /// <summary>Writes the shape of the bars of a series or point.</summary>
        private void WriteBarShape(Group group, OfficeXmlNode series) {
            if (group.IsSolid && group.Kind == "barChart") WriteShape(OfficeOpenXmlChartThreeD.ReadSolid(series));
        }

        // The look that the series start from. Without it the chart as a whole counts as one of boxes.
        private void WriteGroupShape(Group group) {
            if (!group.IsSolid || group.Kind != "barChart") return;
            OfficeChartSolid solid = OfficeOpenXmlChartThreeD.ReadSolid(group.Node.Child(C, "shape").Exists ? group.Node : group.Node.Child(C, "ser"));
            if (solid == OfficeChartSolid.Box) return;
            WriteRecord(0x1006, 0, 0, 0xfffd, 0);
            Begin();
            WriteShape(solid);
            WriteRecord(0x1007, 0, 0, 0, 0xffff, 9, 0x4d);
            WriteAutomaticArea();
            WriteRecord(0x100b, 0);
            WriteRecord(0x1009, 0, 0, 0, 0, 2, 1, 0x4d, 0x4d, 60, 0);
            End();
        }

        private void WriteShape(OfficeChartSolid solid) =>
            WriteRecord(0x105f, solid switch {
                OfficeChartSolid.Cylinder => 0x0001,
                OfficeChartSolid.Cone => 0x0101,
                OfficeChartSolid.ConeToMaximum => 0x0201,
                OfficeChartSolid.Pyramid => 0x0100,
                OfficeChartSolid.PyramidToMaximum => 0x0200,
                _ => 0
            });

        /// <summary>Writes the looks of a surface: automatic ones for its series, and those of its bands, which stand in the file as points of the first series.</summary>
        private void WriteSurfaceFormats(Series series, int index) {
            OfficeXmlNode node = _groups[series.Group].Node;
            bool isNet = IsOn(node.Child(C, "wireframe"));
            Write(null, default, OfficeOpenXmlChartAutomaticColors.ResolveSeries(series.Node, _scheme, _automaticColors, useSpreadsheetDefaultTheme: true) ?? AutomaticLine);
            if (index != 0) return;
            var looks = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode band in node.Child(C, "bandFmts").Children(C, "bandFmt")) {
                if (band.Child(C, "idx").UInt32Val() is uint number && number < MaximumBands) looks[number] = band.Child(C, "spPr");
            }
            // The number of bands follows the steps of the value axis, and the automatic colors follow the number of bands.
            int count = Math.Min(_source.CountSurfaceBands(), MaximumBands);
            if (count == 0) Lose("colors of the bands of a surface");
            OfficeColor[]? colors = OfficeOpenXmlChartAutomaticColors.ResolvePoints(_chartSpace, count, _scheme, useSpreadsheetDefaultTheme: true, chartPart: _chartPart);
            for (int band = 0; band < count; band++) Write(band, looks.TryGetValue((uint)band, out OfficeXmlNode look) ? look : default, colors?[band] ?? AutomaticLine);

            void Write(int? band, OfficeXmlNode look, OfficeColor automatic) {
                WriteRecord(0x1006, band ?? 0xffff, index, index, 0);
                Begin();
                WriteRecord(0x105f, 0);
                Line line = ReadLine(look, isNet ? ReadFill(look, null) ?? automatic : null);
                byte[] lineRecord = WriteLine(line);
                byte[]? areaRecord = null;
                if (isNet) WriteAutomaticArea();
                else areaRecord = WriteArea(ReadFill(look, automatic));
                WriteRecord(0x100b, 0);
                WriteRecord(0x1009, 0, 0, 0, 0, 2, 1, 0x4d, 0x4d, 60, 0);
                EnterBlock(DataFormatBlock, index, band ?? 0xffff);
                WriteExactLine(0, line, lineRecord, areaRecord);
                LeaveBlock();
                End();
            }
        }

        /// <summary>Names the bands that the legend of a surface leaves out, counted from the lowest.</summary>
        private void WriteHiddenBands() {
            foreach (OfficeXmlNode entry in _chart.Child(C, "legend").Children(C, "legendEntry")) {
                if (IsOn(entry.Child(C, "delete")) && entry.Child(C, "idx").UInt32Val() is uint band && band < 0xffff) WriteRecord(0x1043, (int)band, 1);
            }
        }

        // The cells can have changed since the chart stored their values.
        private double[] ReadCurrentNumbers(Reference reference) =>
            _source.TryGetSnapshot(OfficeChartFidelity.BestEffort, out ExcelChartInfo current) && current.Data.Series[0].Values is var values && values.Count == reference.Count
                ? values.Select(static value => double.IsNaN(value) ? 0d : value).ToArray() : ReadNumbers(reference);

        /// <summary>Writes a pie-of-pie or bar-of-pie chart and which slices stand in its second plot.</summary>
        private void WriteSplitPie(OfficeXmlNode node) {
            int count = _series[0].Values.Count;
            int split = node.ChildVal(C, "splitType") switch { "pos" => 0, "val" => 1, "percent" => 2, "cust" => 3, _ => -1 };
            double at = node.Child(C, "splitPos").DoubleVal() ?? 0d;
            IEnumerable<int> own = node.Child(C, "custSplit").Children(C, "secondPiePt").ToList().Select(point => point.UInt32Val())
                .Where(place => place < count).Select(place => (int)place!.Value);
            // Without a limit the program chooses the slices.
            if (split is 0 or 1 or 2 && node.Child(C, "splitPos").DoubleVal() == null) split = -1;
            if (split == 0) at = Math.Floor(at);
            if (split == 2 && at != Math.Floor(at)) {
                // The limit is a whole percentage. Where none next to it chooses the same slices, they are named one by one.
                double[] values = ReadCurrentNumbers(_series[0].Values);
                int[] chosenSlices = Select(at);
                double? same = new[] { Math.Floor(at), Math.Ceiling(at) }.Where(limit => limit is >= 0d and <= 100d && Select(limit).SequenceEqual(chosenSlices)).Select(limit => (double?)limit).FirstOrDefault();
                if (same == null) (split, own) = (3, chosenSlices);
                at = same ?? 0d;

                int[] Select(double limit) => new OfficeChartSecondPlot(false, OfficeChartSecondPlotSplit.Percent, limit, Array.Empty<int>(), 0, 0, false, null).SelectPoints(values).ToArray();
            }
            using (var stream = new MemoryStream()) {
                stream.WriteByte((byte)(node.ChildVal(C, "ofPieType") == "bar" ? 2 : 1));
                stream.WriteByte((byte)(split < 0 ? 1 : 0));
                WriteUInt16(stream, (ushort)Math.Max(0, split));
                WriteUInt16(stream, (ushort)(split == 0 ? Math.Max(0d, Math.Min(at, MaximumPoints)) : 0d));
                WriteUInt16(stream, (ushort)(split == 2 ? Math.Max(0d, Math.Min(at, 100d)) : 0d));
                WriteUInt16(stream, (ushort)Math.Max(5, Math.Min(node.Child(C, "secondPieSize").Int32Val() ?? 75, 200)));
                WriteUInt16(stream, (ushort)Math.Max(0, Math.Min(node.Child(C, "gapWidth").Int32Val() ?? 150, 500)));
                WriteDouble(stream, split == 1 ? at : 0d);
                WriteUInt16(stream, 0);
                WriteRecord(0x1061, stream.ToArray());
            }
            if (split != 3) return;
            // One bit for each point, the first one highest, after bits that fill the first byte. The last bit says that no point is chosen.
            int bits = count + 1, length = 1 + bits / 8, padding = length * 8 - bits;
            var chosen = new byte[length];
            bool any = false;
            foreach (int place in own) {
                Set(place);
                any = true;
            }
            if (!any) Set(count);
            WriteRecord(0x1067, Combine(new[] { (byte)bits, (byte)(bits >> 8) }, chosen));

            void Set(int place) => chosen[(padding + place) / 8] |= (byte)(0x80 >> (padding + place) % 8);
        }
    }
}
