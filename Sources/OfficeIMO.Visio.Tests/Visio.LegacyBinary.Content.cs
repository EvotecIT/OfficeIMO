using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Legacy;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Content of binary drawings beyond the frames of their shapes.</summary>
    public class VisioLegacyBinaryContentTests {
        private static readonly XNamespace Ns = "http://schemas.microsoft.com/visio/2003/core";

        [Fact]
        public void FormattingOutlinesAndOrderMatchTheXmlVisioSavedForTheSameDrawing() {
            XDocument expected = XDocument.Load(Fixture("vdx"));
            XDocument actual = new VisioLegacyBinaryCodec(File.ReadAllBytes(Fixture("vsd")), new VsdImportOptions(), CancellationToken.None).Read();
            var compared = new HashSet<string>();
            foreach (string kind in new[] { "StyleSheet", "Shape" }) {
                XElement[] originals = expected.Descendants(Ns + kind).ToArray(), sheets = actual.Descendants(Ns + kind).ToArray();
                Assert.Equal(originals.Select(sheet => (string?)sheet.Attribute("ID")), sheets.Select(sheet => (string?)sheet.Attribute("ID")));
                foreach ((XElement original, XElement sheet) in originals.Zip(sheets, (first, second) => (first, second))) {
                    foreach (string section in new[] { "Line", "Fill", "TextBlock", "Char", "Para", "Misc", "Group", "Geom" })
                        foreach ((XElement originalRow, XElement row) in original.Elements(Ns + section).Zip(sheet.Elements(Ns + section), (first, second) => (first, second)))
                            Compare(originalRow, row, kind + " " + (string?)sheet.Attribute("ID") + " " + section, compared);
                }
            }
            Assert.Superset(new HashSet<string> { "Rounding", "EndArrow", "BeginArrowSize", "Case", "Pos", "ColorTrans", "IndFirst", "SpLine", "HorzAlign", "Bullet", "DefaultTabStop", "HideText", "DisplayMode", "NoFill", "X", "ShdwPattern", "ShapeShdwOffsetX", "ShapeShdwOffsetY" }, compared);
        }

        [Fact]
        public void NamesAndShapeDataMatchTheXmlVisioSavedForTheSameDrawing() {
            XDocument expected = XDocument.Load(Fixture("vdx"));
            XDocument actual = new VisioLegacyBinaryCodec(File.ReadAllBytes(Fixture("vsd")), new VsdImportOptions(), CancellationToken.None).Read();

            Assert.Equal(Names(expected), Names(actual));
            // The XML also lists the rows a shape leaves to its master, and writes a zero for a field without a value.
            Dictionary<string, XElement> expectedRows = Rows(expected).ToDictionary(Key);
            XElement[] rows = Rows(actual).ToArray();
            Assert.NotEmpty(rows);
            foreach (XElement row in rows) {
                XElement original = expectedRows[Key(row)];
                Assert.Equal((string?)original.Attribute("NameU"), (string?)row.Attribute("NameU"));
                foreach (XElement cell in row.Elements()) {
                    string value = (string)original.Element(cell.Name)!;
                    if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) Assert.Equal(number, double.Parse(cell.Value, CultureInfo.InvariantCulture), 9);
                    else Assert.Equal(value, cell.Value);
                }
            }
            Assert.Contains(rows, row => (string?)row.Element(Ns + "Value") == "4 in." && (string?)row.Element(Ns + "Label") == "Wall thickness" && (string?)row.Element(Ns + "SortKey") == "visWall02");
            Assert.Equal("Building Component", VisioLegacyRoutes.LoadBinary(Fixture("vsd")).Value.Masters.Single(master => master.NameU == "Room").Shape.Data["ShapeClass"]);

            static string[] Names(XDocument document) => document.Descendants().Where(item => item.Name.LocalName is "Master" or "Page" or "Shape" && item.Attribute("NameU") != null)
                .Select(item => item.Name.LocalName + " " + (string?)item.Attribute("ID") + " " + (string?)item.Attribute("NameU")).ToArray();
            static IEnumerable<XElement> Rows(XDocument document) => document.Descendants(Ns + "Prop");
            static string Key(XElement row) => string.Join("/", row.AncestorsAndSelf().Where(item => item.Name.LocalName is "Prop" or "Shape" or "Page" or "Master").Select(item => item.Name.LocalName + (string?)item.Attribute("ID")));
        }

        [Fact]
        public void UnusedAndUnterminatedNamesOfABinaryDrawingAreRead() {
            // The name of the page, an unused entry and a list that also refers to the unused entry.
            byte[] name = Join(Data(4, (0, 1)), Encoding.Unicode.GetBytes("Plan"));
            byte[] list = Join(Data(4, (0, 2)), Data(13, (0, 0), (4, 0), (8, 0)), Data(13, (0, 1), (4, 1), (8, 1)));
            byte[] page = Join(Record(0x15, 0, 0, Data(12, (8, uint.MaxValue))), Record(0x46, 0, 1, new byte[4]), Record(0x92, 1, 2, PageSize(8, 8)),
                Record(0x48, 5, 1, ShapeHeader()), Record(0x9b, 1, 2, Frame(4, 4, 2, 1)));
            byte[] source = Drawing(new Node(0x32, 0x50, null, new Node(0x33, 0x40, name), new Node(0x33, 0x40, new byte[4])),
                new Node(0x27, 0x50, null, new Node(0x15, 0x81, page), new Node(0xc9, 0x40, list), new Node(0x15, 0x81, page)));

            XElement[] pages = new VisioLegacyBinaryCodec(source, new VsdImportOptions(), CancellationToken.None).Read().Descendants(Ns + "Page").ToArray();
            Assert.Equal(new[] { "Plan", "Page-3" }, pages.Select(item => (string?)item.Attribute("Name")));
        }

        [Fact]
        public void ANameOrTextCountsEveryTimeItIsWritten() {
            string shared = new('n', 100);
            byte[] name = Join(Data(4, (0, 1)), Encoding.Unicode.GetBytes(shared + "\0"));
            byte[] row = Data(40, (1, 7), (9, 0xfffffffe), (13, 0xfffffffe), (17, 0xfffffffe), (21, 0xfffffffe));
            row[0] = 0xe8;
            byte[] Page(int rows) => Join(new[] { Record(0x15, 0, 0, Data(12, (8, uint.MaxValue))), Record(0x46, 0, 1, new byte[4]), Record(0x92, 1, 2, PageSize(8, 8)),
                Record(0x48, 5, 1, ShapeHeader()), Record(0x9b, 1, 2, Frame(4, 4, 2, 1)), Record(0x2d, 7, 2, Encoding.Unicode.GetBytes(shared + "\0")), Record(0x6d, 2, 2, new byte[4]) }
                .Concat(Enumerable.Range(0, rows).Select(index => Record(0xb6, (uint)index, 3, row))).ToArray());
            XDocument Read(int limit, int rows, int pages) {
                byte[] list = Join(new[] { Data(4, (0, (uint)pages)) }.Concat(Enumerable.Range(0, pages).Select(index => Data(13, (8, (uint)index)))).ToArray());
                var options = new VsdImportOptions();
                options.Limits.MaxTextCharacters = limit;
                return new VisioLegacyBinaryCodec(Drawing(new Node(0x32, 0x50, null, new Node(0x33, 0x40, name)),
                    new Node(0x27, 0x50, null, Enumerable.Repeat(new Node(0x15, 0x81, Page(rows)), pages).Append(new Node(0xc9, 0x40, list)).ToArray())), options, CancellationToken.None).Read();
            }

            // A page has the name twice, and its shape has the text once in its strings and once for every row.
            Assert.Equal(4, Read(700, 4, 1).Descendants(Ns + "Value").Count(value => value.Value == shared));
            Assert.Throws<OfficeLimitExceededException>(() => Read(700, 5, 1));
            Assert.Equal(3, Read(900, 0, 3).Descendants(Ns + "Page").Count(page => (string?)page.Attribute("Name") == shared));
            Assert.Throws<OfficeLimitExceededException>(() => Read(700, 0, 3));
        }

        [Fact]
        public void NamesWithTheSameBytesAreReadOnce() {
            byte[] name = Join(Data(4, (0, 1)), Encoding.Unicode.GetBytes("Plan\0"));
            // Both name entries point at the bytes of the first.
            byte[] list = Join(Data(4, (0, 2)), Data(13), Data(13, (0, 1), (4, 1), (8, 1)));
            byte[] page = Join(Record(0x15, 0, 0, Data(12, (8, uint.MaxValue))), Record(0x46, 0, 1, new byte[4]), Record(0x92, 1, 2, PageSize(8, 8)),
                Record(0x48, 5, 1, ShapeHeader()), Record(0x9b, 1, 2, Frame(4, 4, 2, 1)));
            var shared = new Node(0x33, 0x40, name);
            byte[] source = Drawing(new Node(0x32, 0x50, null, shared, shared), new Node(0x27, 0x50, null, new Node(0x15, 0x81, page), new Node(0x15, 0x81, page), new Node(0xc9, 0x40, list)));

            string[] names = new VisioLegacyBinaryCodec(source, new VsdImportOptions(), CancellationToken.None).Read().Descendants(Ns + "Page").Select(item => (string)item.Attribute("Name")!).ToArray();
            Assert.Equal(new[] { "Plan", "Plan" }, names);
            Assert.Same(names[0], names[1]);
        }

        [Fact]
        public void DrawingOrderCurvesPicturesAndLineTextOfABinaryDrawingAreRead() {
            // Rows and shapes are stored in the order they were added. Lists hold the order they are drawn in.
            byte[] curve = Join(
                Record(0x15, 0, 0, Data(12, (8, uint.MaxValue))),
                Record(0x46, 0, 1, new byte[4]), Record(0x92, 1, 2, PageSize(8, 8)),
                Order(0x65, 2, 2, 1, 0), Record(0x83, 0, 3, Data(4, (0, 5))), Record(0x83, 1, 3, Data(4, (0, 9))),
                Record(0x48, 5, 1, ShapeHeader()), Record(0x9b, 1, 2, Frame(4, 4, 2, 1)),
                Order(0x6c, 2, 2, 0, 1, 2, 3, 4), Record(0xc3, 3, 3, CurveRow(2, 1, 7)), Record(0xc3, 4, 3, CurveRow(2, 2, 0xfffffffe)), Record(0x89, 0, 3, new byte[3]),
                Record(0x8b, 2, 3, Numbers((1, 1), (10, 0))), Record(0x8a, 1, 3, Numbers((1, 0), (10, 0))), Record(0xd1, 7, 2, CurvePoints((1.5, 1), (2, 0.5))),
                Record(0x48, 9, 1, ShapeHeader()), Record(0x9b, 1, 2, Frame(4, 2, 4, 0)), Record(0x9d, 2, 2, Numbers((1, 2), (10, 2), (19, 6), (28, 2))),
                Record(0xe, 3, 2, Join(new byte[8], Encoding.Unicode.GetBytes("on the line"))));
            byte[] source = Drawing(
                // Style sheets carry a page record without sizes.
                new Node(0x1a, 0x80, Join(Record(0x4a, 0, 1, Enumerable.Repeat((byte)0xff, 68).ToArray()), Record(0x92, 1, 2, PageSize(0, 0)))),
                new Node(0x27, 0x50, null, new Node(0x15, 0x81, curve),
                    new Node(0x15, 0x51, Data(12, (8, uint.MaxValue)), new Node(0x46, 0x50, new byte[4], Leaf(0x92, PageSize(8, 8))), Picture(Bitmap()))));

            using var input = new MemoryStream(source);
            VisioDocument document = VisioLegacyRoutes.LoadBinary(input).Value;
            Assert.Equal(2, document.Pages.Count);
            string first = document.Pages[0].ToSvgText();
            Assert.True(first.IndexOf("data-visio-connector-id=\"9\"", StringComparison.Ordinal) is >= 0 and int line
                && line < first.IndexOf("data-visio-shape-id=\"5\"", StringComparison.Ordinal));
            XElement outline = new VisioLegacyBinaryCodec(source, new VsdImportOptions(), CancellationToken.None).Read().Descendants(Ns + "Geom").Single();
            Assert.Equal(new[] { "MoveTo", "LineTo", "NURBSTo", "NURBSTo" }, outline.Elements().Where(row => row.Attribute("IX") != null).Select(row => row.Name.LocalName));
            Assert.Equal("NURBS(1, 2, 1, 1, 1.5, 1, 0, 1, 2, 0.5, 0, 1)", outline.Element(Ns + "NURBSTo")!.Element(Ns + "E")!.Value);
            // The second curve takes its points from the master.
            Assert.Null(outline.Elements(Ns + "NURBSTo").Last().Element(Ns + "E"));
            VisioConnectorLabelPlacement label = Assert.Single(document.Pages[0].Connectors).LabelPlacement!;
            Assert.Equal((4D, 2D), (label.AbsolutePinX, label.AbsolutePinY));
            Assert.Contains("data:image/", document.Pages[1].ToSvgText());
        }

        [Fact]
        public void PictureThatIsNoImageIsReportedAsAnObjectAndPicturesHaveABudget() {
            byte[] PictureDrawing(byte[] content) => Drawing(new Node(0x27, 0x50, null,
                new Node(0x15, 0x51, Data(12, (8, uint.MaxValue)), new Node(0x46, 0x50, new byte[4], Leaf(0x92, PageSize(8, 8))), Picture(content))));

            using var opaque = new MemoryStream(PictureDrawing(new byte[60]));
            Assert.True(VisioLegacyRoutes.LoadBinary(opaque).Report.InertContent.HasFlag(LegacyInertContentKinds.EmbeddedObjects));
            using var image = new MemoryStream(PictureDrawing(Bitmap()));
            Assert.False(VisioLegacyRoutes.LoadBinary(image).Report.InertContent.HasFlag(LegacyInertContentKinds.EmbeddedObjects));
            var options = new VsdImportOptions();
            // A bitmap of 44 bytes becomes a file of 58.
            options.Limits.MaxResourceBytes = 44 + 58;
            new VisioLegacyBinaryCodec(PictureDrawing(Bitmap()), options, CancellationToken.None).Read();
            options.Limits.MaxResourceBytes--;
            Assert.Throws<OfficeLimitExceededException>(() => new VisioLegacyBinaryCodec(PictureDrawing(Bitmap()), options, CancellationToken.None).Read());
        }

        private static Node Picture(byte[] content) => new(0x4e, 0x50, ShapeHeader(), Leaf(0x9b, Frame(4, 4, 2, 2)),
            Leaf(0x98, Numbers(37, (1, 0), (10, 0), (19, 2), (28, 2)), 36, 1), Leaf(0xc, content));

        private sealed class Node {
            internal Node(uint type, ushort format, byte[]? data, params Node[] children) { Type = type; Format = format; Data = data ?? new byte[4]; Children = children; }
            internal uint Type { get; }
            internal ushort Format { get; }
            internal byte[] Data { get; }
            internal Node[] Children { get; }
        }

        private static Node Leaf(uint type, byte[] data, int at = -1, byte value = 0) {
            if (at >= 0) data[at] = value;
            return new Node(type, 0x80, data);
        }

        /// <summary>A version 11 drawing with the given streams below its trailer.</summary>
        private static byte[] Drawing(params Node[] nodes) {
            var native = new byte[4096];
            Encoding.ASCII.GetBytes("Visio (TM) Drawing\r\n\0").CopyTo(native, 0);
            native[26] = 11;
            int end = 64;
            // A node given twice is stored once, with two pointers to it.
            var written = new Dictionary<Node, int>();
            Write(new Node(0x14, 0x50, null, nodes), 36);
            return VisioLegacyBinaryBoundsTests.CompoundStream(native);

            void Write(Node node, int pointer) {
                bool table = node.Format >> 4 == 5;
                bool again = written.TryGetValue(node, out int start);
                if (!again) written.Add(node, start = end);
                int first = start + node.Data.Length + 12;
                int length = node.Data.Length + (table ? 12 + node.Children.Length * 18 : 0);
                if (!again) end += length;
                Assert.True(end <= native.Length);
                node.Data.CopyTo(native, start);
                VisioLegacyBinaryBoundsTests.U32(native, pointer, node.Type);
                VisioLegacyBinaryBoundsTests.U32(native, pointer + 8, (uint)start);
                VisioLegacyBinaryBoundsTests.U32(native, pointer + 12, (uint)length);
                VisioLegacyBinaryBoundsTests.U16(native, pointer + 16, node.Format);
                if (!table || again) return;
                VisioLegacyBinaryBoundsTests.U32(native, start, (uint)node.Data.Length + 4);
                VisioLegacyBinaryBoundsTests.U32(native, first - 8, (uint)node.Children.Length);
                for (int index = 0; index < node.Children.Length; index++) Write(node.Children[index], first + index * 18);
            }
        }

        private static byte[] Record(uint type, uint id, ushort level, byte[] data, byte[]? trailer = null) {
            var record = new byte[19 + data.Length + (type == 0xd1 ? 0 : 12)];
            VisioLegacyBinaryBoundsTests.U32(record, 0, type);
            VisioLegacyBinaryBoundsTests.U32(record, 4, id);
            VisioLegacyBinaryBoundsTests.U32(record, 8, 1);
            VisioLegacyBinaryBoundsTests.U32(record, 12, (uint)data.Length);
            VisioLegacyBinaryBoundsTests.U16(record, 16, level);
            data.CopyTo(record, 19);
            trailer?.CopyTo(record, 19 + data.Length);
            return record;
        }

        /// <summary>A list record. Its last two entries follow the counted bytes.</summary>
        private static byte[] Order(uint type, uint id, ushort level, params uint[] rows) {
            byte[] all = Data(32 + rows.Length * 4, rows.Select((row, index) => (32 + index * 4, row)).Append((20, (uint)rows.Length)).ToArray());
            return Record(type, id, level, all.Take(all.Length - 8).ToArray(), all.Skip(all.Length - 8).ToArray());
        }

        private static byte[] Data(int length, params (int Offset, uint Value)[] values) {
            var data = new byte[length];
            foreach (var item in values) VisioLegacyBinaryBoundsTests.U32(data, item.Offset, item.Value);
            return data;
        }

        private static byte[] Numbers(params (int Offset, double Value)[] values) => Numbers(values.Max(item => item.Offset) + 8, values);
        private static byte[] Numbers(int length, params (int Offset, double Value)[] values) {
            var data = new byte[length];
            foreach (var item in values) BitConverter.GetBytes(item.Value).CopyTo(data, item.Offset);
            return data;
        }

        private static byte[] ShapeHeader() {
            byte[] header = Enumerable.Repeat((byte)0xff, 72).ToArray();
            VisioLegacyBinaryBoundsTests.U32(header, 10, 0);
            return header;
        }

        private static byte[] PageSize(double width, double height) => Numbers((1, width), (10, height), (37, width > 0 ? 1 : 0), (46, width > 0 ? 1 : 0));
        private static byte[] Frame(double x, double y, double width, double height) =>
            Numbers(65, (1, x), (10, y), (19, width), (28, height), (37, width / 2), (46, height / 2));

        private static byte[] CurveRow(double x, double y, uint points) {
            byte[] row = Numbers(59, (1, x), (10, y), (26, 1), (42, 1));
            row[50] = 0xe9;
            VisioLegacyBinaryBoundsTests.U32(row, 55, points);
            return row;
        }

        private static byte[] CurvePoints(params (double X, double Y)[] points) {
            byte[] data = Numbers(32 + points.Length * 32, points.SelectMany((point, index) =>
                new[] { (32 + index * 32, point.X), (40 + index * 32, point.Y), (56 + index * 32, 1D) }).Append((16, 1D)).ToArray());
            data[0] = 0x82; data[24] = 2; data[26] = data[27] = 1;
            VisioLegacyBinaryBoundsTests.U32(data, 28, (uint)points.Length);
            return data;
        }

        /// <summary>One red pixel, stored without the header of a bitmap file.</summary>
        private static byte[] Bitmap() {
            byte[] data = Data(44, (0, 40), (4, 1), (8, 1), (12, 1 | 24 << 16));
            data[42] = 0xff;
            return data;
        }

        private static byte[] Join(params byte[][] parts) => parts.SelectMany(part => part).ToArray();

        private static void Compare(XElement original, XElement row, string location, HashSet<string> compared) {
            foreach (XElement cell in row.Elements()) {
                XElement? source = original.Elements(cell.Name).FirstOrDefault(other => (string?)other.Attribute("IX") == (string?)cell.Attribute("IX"));
                // Every outline row must have the kind the XML gives it.
                if (cell.HasElements && location.EndsWith(" Geom", StringComparison.Ordinal)) Assert.True(source != null, location + " " + cell.Name.LocalName + " " + (string?)cell.Attribute("IX"));
                // The XML names palette colors that the binary drawing also stores as red, green and blue.
                if (source == null || cell.Value.StartsWith("#", StringComparison.Ordinal)) continue;
                string at = location + " " + cell.Name.LocalName;
                if (cell.HasElements) Compare(source, cell, at, compared);
                // The binary drawing keeps transparency in one byte.
                else if (double.TryParse(source.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)) {
                    Assert.True(double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double read) && Math.Abs(value - read) < (cell.Name.LocalName.EndsWith("Trans", StringComparison.Ordinal) ? 0.5 / 255 : 1e-6), at + ": " + source.Value + " / " + cell.Value);
                    compared.Add(cell.Name.LocalName);
                }
            }
        }

        private static string Fixture(string extension) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "LegacyBinary", "pronom-visio2003." + extension);
    }
}
