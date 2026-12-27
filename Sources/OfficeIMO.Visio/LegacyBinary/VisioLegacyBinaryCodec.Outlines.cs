using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    internal sealed partial class VisioLegacyBinaryCodec {
        private static int OutlineRows(XElement geometry) => geometry.Elements().Count(element => element.Attribute("IX") != null);

        /// <summary>A shape with an outline of its own lists every row it has, so later rows of its master are not used.</summary>
        private void DeleteMasterRows(XElement shape, int[] masterRows) {
            int index = 0;
            foreach (var geometry in shape.Elements(Ns + "Geom")) {
                if (index == masterRows.Length) return;
                int own = OutlineRows(geometry);
                _container.CountRecords(Math.Max(0, masterRows[index] - own));
                for (int row = own + 1; row <= masterRows[index]; row++)
                    geometry.Add(new XElement(Ns + "LineTo", new XAttribute("IX", row), new XAttribute("Del", "1")));
                index++;
            }
        }

        private XElement? OutlineRow(VisioBinaryChunks.Chunk chunk, Dictionary<uint, VisioBinaryChunks.Chunk> points) {
            (string name, int cells) = chunk.Type switch {
                0x8a => ("MoveTo", 2), 0x8b => ("LineTo", 2), 0x8c => ("ArcTo", 3), 0x8d => ("InfiniteLine", 4),
                0x8f => ("Ellipse", 6), 0x90 => ("EllipticalArcTo", 6), 0xa5 => ("SplineStart", 2), 0xa6 => ("SplineKnot", 2),
                0xc1 => ("PolylineTo", 2), _ => ("NURBSTo", 2)
            };
            var row = new XElement(Ns + name);
            for (int index = 0; index < cells; index++) row.Add(Cell(index < 2 ? "XY"[index].ToString() : "ABCD"[index - 2].ToString(), chunk.Number(1 + index * 9)));
            // Knots and weights have no unit byte before them.
            switch (chunk.Type) {
                case 0xa5: row.Add(Cell("A", chunk.Number(18)), Cell("B", chunk.Number(26)), Cell("C", chunk.Number(34)), Cell("D", chunk.Byte(42))); break;
                case 0xa6: row.Add(Cell("A", chunk.Number(18))); break;
                case 0xc1:
                    if (UsesMasterPoints(chunk, 18)) break;
                    if (Points(chunk, 18, points) is not string polyline) return null;
                    row.Add(Cell("A", polyline)); break;
                case 0xc3:
                    row.Add(Cell("A", chunk.Number(18)), Cell("B", chunk.Number(26)), Cell("C", chunk.Number(34)), Cell("D", chunk.Number(42)));
                    if (UsesMasterPoints(chunk, 50)) break;
                    if (Points(chunk, 50, points) is not string curve) return null;
                    row.Add(Cell("E", curve)); break;
            }
            return row;
        }

        /// <summary>Whether the points of a row are those of the same row in the shape's master. The row then leaves the cell out.</summary>
        private static bool UsesMasterPoints(VisioBinaryChunks.Chunk row, int offset) => row.Byte(offset) == 0xe9 && row.U32(offset + 5) == 0xfffffffe;

        /// <summary>Reads the points a polyline or curve row refers to, written as the formula of the modern format.</summary>
        private string? Points(VisioBinaryChunks.Chunk row, int offset, Dictionary<uint, VisioBinaryChunks.Chunk> points) {
            if (row.Byte(offset) != 0xe9 || !points.TryGetValue(row.U32(offset + 5), out var data)) return null;
            bool curve = row.Type == 0xc3;
            if (data.Byte(0) != (curve ? 0x82 : 0x80)) return null;
            uint count = data.U32(curve ? 28 : 18);
            int start = curve ? 32 : 22, size = curve ? 32 : 16;
            if (count > (data.Length - start) / size) throw new InvalidDataException("Binary Visio curve points are truncated.");
            _container.CountRecords((int)count);
            var output = new StringBuilder(curve ? "NURBS(" : "POLYLINE(");
            if (curve) Append(data.Number(16)).Append(data.Byte(24) | data.Byte(25) << 8).Append(", ");
            output.Append(data.Byte(curve ? 26 : 16)).Append(", ").Append(data.Byte(curve ? 27 : 17));
            for (int position = start; position < start + (int)count * size; position += 8) {
                output.Append(", ");
                output.Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(data.Number(position), CultureInfo.InvariantCulture));
            }
            return output.Append(')').ToString();

            StringBuilder Append(double value) => output.Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture)).Append(", ");
        }

        /// <summary>Splits text where the formatting of characters or paragraphs changes. Each run has a length; the last one takes the rest.</summary>
        private XElement ReadText(string source, IReadOnlyDictionary<uint, string> fields, List<uint> characterRuns, List<uint> paragraphs) {
            var text = new XElement(Ns + "Text");
            var changes = new SortedDictionary<int, List<XElement>>();
            AddChanges(paragraphs, "pp");
            AddChanges(characterRuns, "cp");
            bool expands = source.IndexOf('\ufffc') >= 0;
            int start = 0;
            uint field = 0;
            foreach (var change in changes) {
                AddPart(change.Key);
                text.Add(change.Value);
            }
            AddPart(source.Length);
            return text;

            void AddChanges(List<uint> runs, string name) {
                if (runs.Count < 2) return;
                long position = 0;
                for (int index = 0; index < runs.Count && position < source.Length; index++) {
                    if (!changes.TryGetValue((int)position, out var markers)) changes.Add((int)position, markers = new());
                    markers.Add(new XElement(Ns + name, new XAttribute("IX", index)));
                    position += runs[index];
                }
            }
            void AddPart(int end) {
                if (end == start) return;
                string part = source.Substring(start, end - start);
                start = end;
                if (expands) {
                    uint first = field;
                    foreach (char character in part) if (character == '\ufffc') field++;
                    // Expanded fields count as text as well as their source.
                    part = Text(ExpandCachedTextFields(part, fields, _options.Limits.MaxTextCharacters - _characters, _token, first));
                }
                text.Add(new XText(part));
            }
        }

        private bool AddPicture(XElement sheet, VisioBinaryChunks.Chunk chunk, int kind) {
            const int BitmapHeader = 40;
            string? type = kind switch { 1 => "Bitmap", 4 => "EnhMetaFile", _ => null };
            if (type == null) { _embeddedObjects = true; Unmapped(chunk.Type); return false; }
            if (chunk.Length > _options.MaxDecompressedBytes - _pictureBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxDecompressedBytes", _options.MaxDecompressedBytes, message: "Binary Visio cumulative decoded-byte budget exceeded.");
            // The limit covers the stored picture and the bitmap made from it.
            int prefix = kind == 1 && chunk.Length > BitmapHeader && chunk.U32(0) == BitmapHeader ? 14 : 0;
            long resourceBytes = 2L * chunk.Length + prefix;
            if (resourceBytes > _options.Limits.MaxResourceBytes - _resourceBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxResourceBytes", _options.Limits.MaxResourceBytes, message: "Binary Visio picture budget exceeded.");
            _pictureBytes += chunk.Length;
            _resourceBytes += resourceBytes;
            var bytes = new byte[prefix + chunk.Length];
            Buffer.BlockCopy(chunk.Data, chunk.Offset, bytes, prefix, chunk.Length);
            if (prefix != 0) {
                // The bitmap is stored without its file header.
                int depth = chunk.Byte(14) | chunk.Byte(15) << 8;
                uint colors = chunk.U32(32);
                if (colors == 0 && depth <= 8) colors = 1u << depth;
                long pixels = prefix + BitmapHeader + (long)Math.Min(colors, 256) * 4 + (chunk.U32(16) == 3 ? 12 : 0);
                bytes[0] = (byte)'B'; bytes[1] = (byte)'M';
                for (int index = 0; index < 4; index++) {
                    bytes[2 + index] = (byte)(bytes.Length >> (index * 8));
                    bytes[10 + index] = (byte)(pixels >> (index * 8));
                }
            }
            sheet.Add(new XElement(Ns + "ForeignData", new XAttribute("ForeignType", type), Convert.ToBase64String(bytes)));
            return true;
        }
    }
}
