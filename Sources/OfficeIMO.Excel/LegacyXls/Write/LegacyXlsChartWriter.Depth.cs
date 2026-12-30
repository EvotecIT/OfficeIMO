using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // 3-D charts: their view, walls, floor, bar shapes and the axis of their series. Also the bands of surfaces and the second plot of split pies.
    internal sealed partial class LegacyXlsChartWriter {
        /// <summary>Writes the view of a 3-D chart.</summary>
        private void WriteView(Group group) {
            OfficeChartThreeD? view = OfficeOpenXmlChartThreeD.Read(_plot, _scheme);
            if (view == null) return;
            bool isPie = group.Kind == "pieChart", isHorizontal = IsHorizontal(group);
            // Bars that lie down can't be turned as far as the others.
            int most = isHorizontal ? 44 : 90, least = isPie || isHorizontal ? 0 : -90;
            int elevation = Keep(view.Elevation, least, most), rotation = Keep(view.Rotation, 0, isHorizontal ? 44 : 360);
            int perspective = Keep(_chart.Child(C, "view3D").Child(C, "perspective").DoubleVal() ?? 30d, 0, 199);
            int flags = isPie ? 0 : 0x10 | (view.RightAngles ? 0 : 1) | (group.Kind == "barChart" && !view.SeriesAlongDepth ? 2 : 0) | (view.HeightPercent == null ? 4 : 0);
            WriteRecord(0x103a, rotation, elevation, perspective, (int)Math.Round(view.HeightPercent ?? 100d), (int)Math.Round(view.DepthPercent),
                (int)Math.Round(view.GapDepthPercent), flags);

            int Keep(double value, int from, int to) {
                int angle = (int)Math.Round(value), kept = Math.Max(from, Math.Min(angle, to));
                if (kept != angle) Lose("angles of a 3-D view beyond those of the format");
                return kept;
            }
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
            if (!group.IsSolid || group.Kind != "barChart") return;
            WriteRecord(0x105f, OfficeOpenXmlChartThreeD.ReadSolid(series) switch {
                OfficeChartSolid.Cylinder => 0x0001,
                OfficeChartSolid.Cone => 0x0101,
                OfficeChartSolid.ConeToMaximum => 0x0201,
                OfficeChartSolid.Pyramid => 0x0100,
                OfficeChartSolid.PyramidToMaximum => 0x0200,
                _ => 0
            });
        }

        /// <summary>Writes a surface. Excel gives its bands the colors of the workbook's palette.</summary>
        private void WriteSurface(OfficeXmlNode node) {
            WriteRecord(0x103f, IsOn(node.Child(C, "wireframe")) ? 0 : 1);
            if (node.Child(C, "bandFmts").Descendants(C, "spPr").Any(look => look.FirstChild.Exists)) Lose("own looks of the bands of a surface");
        }

        // The series of a surface have no look, only its bands.
        private void WriteSurfaceSeriesFormat(int index) {
            WriteRecord(0x1006, 0xffff, index, index, 0);
            Begin();
            WriteRecord(0x1007, 0, 0, 0, 0xffff, 9, 0x4d);
            WriteAutomaticArea();
            WriteRecord(0x100b, 0);
            End();
        }

        /// <summary>Names the bands that the legend of a surface leaves out, counted from the lowest.</summary>
        private void WriteHiddenBands() {
            foreach (OfficeXmlNode entry in _chart.Child(C, "legend").Children(C, "legendEntry")) {
                if (IsOn(entry.Child(C, "delete")) && entry.Child(C, "idx").UInt32Val() is uint band && band < 0xffff) WriteRecord(0x1043, (int)band, 1);
            }
        }

        /// <summary>Writes a pie-of-pie or bar-of-pie chart and which slices stand in its second plot.</summary>
        private void WriteSplitPie(OfficeXmlNode node) {
            int count = _series[0].Values.Count;
            int split = node.ChildVal(C, "splitType") switch { "pos" => 0, "val" => 1, "percent" => 2, "cust" => 3, _ => -1 };
            double at = node.Child(C, "splitPos").DoubleVal() ?? 0d;
            using (var stream = new MemoryStream()) {
                stream.WriteByte((byte)(node.ChildVal(C, "ofPieType") == "bar" ? 2 : 1));
                stream.WriteByte((byte)(split < 0 ? 1 : 0));
                WriteUInt16(stream, (ushort)Math.Max(0, split));
                WriteUInt16(stream, (ushort)(split == 0 ? Math.Max(0d, Math.Min(Math.Round(at), MaximumPoints)) : 0d));
                WriteUInt16(stream, (ushort)(split == 2 ? Math.Max(0d, Math.Min(Math.Round(at), 100d)) : 0d));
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
            foreach (OfficeXmlNode point in node.Child(C, "custSplit").Children(C, "secondPiePt")) {
                if (point.UInt32Val() is not uint place || place >= count) continue;
                Set((int)place);
                any = true;
            }
            if (!any) Set(count);
            WriteRecord(0x1067, Combine(new[] { (byte)bits, (byte)(bits >> 8) }, chosen));

            void Set(int place) => chosen[(padding + place) / 8] |= (byte)(0x80 >> (padding + place) % 8);
        }
    }
}
