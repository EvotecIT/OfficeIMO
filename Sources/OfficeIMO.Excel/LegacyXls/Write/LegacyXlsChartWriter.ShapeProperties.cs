using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // What the BIFF8 records only approximate, such as the width of a line, follows them as DrawingML. Excel uses it while its
    // checksum agrees with the records, and older programs skip it.
    internal sealed partial class LegacyXlsChartWriter {
        private const ushort SheetBlock = 0x0d, AxisGroupBlock = 0x00, AxisBlock = 0x04, ChartGroupBlock = 0x05, FrameBlock = 0x07,
            LegendBlock = 0x09, SeriesBlock = 0x0c, DataFormatBlock = 0x0e;
        private static readonly uint[] ChecksumTable = BuildChecksumTable();
        private readonly List<Block> _blocks = new();

        /// <summary>A part of the chart that newer records belong to. Its start and end are written only when it has such records.</summary>
        private sealed class Block {
            internal Block(params int[] identity) => Identity = identity;

            internal int[] Identity { get; }

            internal bool IsOpen { get; set; }
        }

        private void EnterBlock(ushort kind, int context = 0, int instance = 0, int secondInstance = 0) =>
            _blocks.Add(new Block(kind, context, instance, secondInstance));

        private void LeaveBlock() {
            Block block = _blocks[_blocks.Count - 1];
            _blocks.RemoveAt(_blocks.Count - 1);
            if (block.IsOpen) WriteRecord(0x0853, 0x0853, 0, block.Identity[0], 0, 0, 0);
        }

        private void OpenBlocks() {
            foreach (Block block in _blocks) {
                if (block.IsOpen) continue;
                WriteRecord(0x0852, 0x0852, 0, block.Identity[0], block.Identity[1], block.Identity[2], block.Identity[3]);
                block.IsOpen = true;
            }
        }

        /// <summary>Writes the exact form of a line when the record before it only comes close.</summary>
        private void WriteExactLine(int context, Line line, byte[] lineRecord, byte[]? areaRecord = null) {
            if (line.Color == null || !line.IsApproximate) return;
            WriteShapeProperties(context, lineRecord, areaRecord == null ? null : ReadFillColors(areaRecord, areaRecord),
                (areaRecord == null ? string.Empty : BuildFill(areaRecord[8] == 0 ? null : areaRecord)) + BuildLine(line));
        }

        // A series drawn as a line has no fill of its own to describe.
        private void WriteExactSeriesLine(Line line, byte[] lineRecord, byte[] areaRecord, bool hasFill) {
            if (hasFill) WriteExactLine(0, line, lineRecord, areaRecord);
            else if (line.Color != null && line.IsApproximate) WriteShapeProperties(0, lineRecord, ReadFillColors(areaRecord, areaRecord), BuildLine(line));
        }

        /// <summary>Writes the fill and border of markers. Without them Excel draws the border as wide as the line of the series.</summary>
        private void WriteExactMarker(OfficeXmlNode marker, byte[] markerRecord, byte[] areaRecord) {
            bool hasFill = (markerRecord[10] & 0x10) == 0, hasBorder = (markerRecord[10] & 0x20) == 0;
            double width = marker.Child(C, "spPr").Child(A, "ln").Int64Attribute("w") / EmusPerPoint ?? 0.75d;
            string border = hasBorder ? $"<a:ln w=\"{ToEmus(width)}\">{BuildSolidFill(markerRecord, 0)}</a:ln>" : "<a:ln><a:noFill/></a:ln>";
            WriteShapeProperties(1, null, ReadFillColors(markerRecord, areaRecord), (hasFill ? BuildSolidFill(markerRecord, 4) : "<a:noFill/>") + border);
        }

        private void WriteShapeProperties(int context, byte[]? lineRecord, byte[]? fillColors, string content) {
            OpenBlocks();
            uint checksum = 0;
            if (lineRecord != null) {
                // Color index, dash, width code from 0, whether the line is automatic, and the color.
                checksum = AddToChecksum(checksum, lineRecord[10], lineRecord[4], unchecked((byte)(lineRecord[6] + 1)), (byte)((lineRecord[8] & 1) << 7),
                    lineRecord[0], lineRecord[1], lineRecord[2], lineRecord[3]);
            }
            if (fillColors != null) checksum = AddToChecksum(checksum, fillColors);
            byte[] xml = System.Text.Encoding.ASCII.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
                + $"<a:spPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">{content}</a:spPr>");
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x08a4);
            stream.Write(new byte[10], 0, 10);
            WriteUInt16(stream, (ushort)context);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, checksum);
            WriteUInt32(stream, (uint)xml.Length);
            stream.Write(xml, 0, xml.Length);
            WriteRecord(0x08a4, stream.ToArray());
        }

        // Both colors of a fill or marker, and the pattern of the fill record.
        private static byte[] ReadFillColors(byte[] colors, byte[] areaRecord) {
            var result = new byte[9];
            Array.Copy(colors, result, 8);
            result[8] = areaRecord[8];
            return result;
        }

        private static string BuildFill(byte[]? areaRecord) => areaRecord == null ? "<a:noFill/>" : BuildSolidFill(areaRecord, 0);

        private static string BuildLine(Line line) => $"<a:ln w=\"{ToEmus(line.Points)}\">{BuildSolidFill(BitConverter.GetBytes(line.Color!.Value.Rgb), 0)}"
            + (line.DashName is { } dash ? $"<a:prstDash val=\"{dash}\"/>" : string.Empty) + "</a:ln>";

        private static string BuildSolidFill(byte[] colors, int offset) =>
            $"<a:solidFill><a:srgbClr val=\"{colors[offset]:X2}{colors[offset + 1]:X2}{colors[offset + 2]:X2}\"/></a:solidFill>";

        private static string ToEmus(double points) =>
            ((long)Math.Round(Math.Max(0d, Math.Min(points, 1584d)) * EmusPerPoint)).ToString(CultureInfo.InvariantCulture);

        // The checksum of Office binary files, [MS-OSHARED] 2.4.3: most significant bit first, polynomial 0xAF, starting from 0.
        private static uint AddToChecksum(uint checksum, params byte[] data) {
            foreach (byte value in data) checksum = checksum << 8 ^ ChecksumTable[checksum >> 24 ^ value];
            return checksum;
        }

        private static uint[] BuildChecksumTable() {
            var table = new uint[256];
            for (uint index = 0; index < table.Length; index++) {
                uint value = index << 24;
                for (int bit = 0; bit < 8; bit++) value = (value & 0x80000000U) != 0 ? value << 1 ^ 0xafU : value << 1;
                table[index] = value;
            }
            return table;
        }
    }
}
