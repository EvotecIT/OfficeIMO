using System.Globalization;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    private static readonly XNamespace SvgNamespace = "http://www.w3.org/2000/svg";

    [Fact]
    public void MetafileSvgConverterMapsEmfShapesAndTextThroughTheWindowAndViewport() {
        var records = new List<byte[]> {
            EmfRecord(17, 8),                                   // SETMAPMODE anisotropic
            EmfRecord(9, 1000, 1000),                           // SETWINDOWEXTEX
            EmfRecord(11, 100, 100),                            // SETVIEWPORTEXTEX
            EmfRecord(39, 1, 0, 0x0000FF, 0),                   // CREATEBRUSHINDIRECT red
            EmfRecord(37, 1),                                   // SELECTOBJECT
            EmfRecord(37, unchecked((int)0x80000008)),          // SELECTOBJECT stock NULL_PEN
            EmfRecord(43, 100, 200, 500, 600),                  // RECTANGLE
            EmfText("Label", 300, 700)
        };
        byte[] emf = BuildEmf(100, 100, records);

        Assert.True(OfficeMetafileSvgConverter.TryConvert(emf, out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        XElement rectangle = Assert.Single(document.Descendants(SvgNamespace + "path"));
        Assert.Equal("#ff0000", (string?)rectangle.Attribute("fill"));
        Assert.Equal("none", (string?)rectangle.Attribute("stroke"));
        Assert.Equal("M10 20L50 20L50 60L10 60Z", (string?)rectangle.Attribute("d"));
        XElement text = Assert.Single(document.Descendants(SvgNamespace + "text"));
        Assert.Equal("Label", text.Value);
        Assert.Equal("30", (string?)text.Attribute("x")?.Value.Split(' ')[0]);
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
        Assert.NotNull(drawing);
    }

    [Fact]
    public void MetafileSvgConverterDrawsAPlaceableWmfPolygonInItsFrame() {
        var records = new List<byte[]> {
            WmfRecord(0x020B, 0, 0),                            // SETWINDOWORG
            WmfRecord(0x020C, 200, 400),                        // SETWINDOWEXT (y, x)
            WmfRecord(0x02FC, 0, 0xFF00, 0x0000, 0),            // CREATEBRUSHINDIRECT green
            WmfRecord(0x012D, 0),                               // SELECTOBJECT
            WmfRecord(0x0324, 3, 0, 0, 400, 0, 200, 200)        // POLYGON
        };
        byte[] wmf = BuildPlaceableWmf(0, 0, 400, 200, 1440, records);

        Assert.True(OfficeMetafileSvgConverter.TryConvert(wmf, out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        XElement root = document.Root!;
        Assert.Equal("0 0 400 200", (string?)root.Attribute("viewBox"));
        Assert.Equal("20pt", (string?)root.Attribute("width"));
        XElement polygon = Assert.Single(document.Descendants(SvgNamespace + "path"));
        Assert.Equal("#00ff00", (string?)polygon.Attribute("fill"));
        Assert.Equal("M0 0L400 0L200 200Z", (string?)polygon.Attribute("d"));
    }

    [Fact]
    public void MetafileSvgConverterReportsDrawingRecordsItCannotDraw() {
        var rectangle = EmfRecord(43, 100, 200, 500, 600);              // RECTANGLE
        var invert = EmfRecord(73, 0, 0, 100, 100, 0);                  // INVERTRGN
        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { rectangle }), out _, out bool emfComplete));
        Assert.True(emfComplete);
        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { rectangle, invert }), out _, out bool emfWithInvertComplete));
        Assert.False(emfWithInvertComplete);

        var polygon = WmfRecord(0x0324, 3, 0, 0, 400, 0, 200, 200);      // POLYGON
        var invertRegion = WmfRecord(0x012A, 0);                         // INVERTREGION
        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildPlaceableWmf(0, 0, 400, 200, 1440, new List<byte[]> { polygon }), out _, out bool wmfComplete));
        Assert.True(wmfComplete);
        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildPlaceableWmf(0, 0, 400, 200, 1440, new List<byte[]> { polygon, invertRegion }), out _, out bool wmfWithInvertComplete));
        Assert.False(wmfWithInvertComplete);
    }

    [Fact]
    public void MetafileSvgConverterSkipsShapesDrawnWithTheNoOperationMix() {
        var records = new List<byte[]> {
            WmfRecord(0x020B, 0, 0),                            // SETWINDOWORG
            WmfRecord(0x020C, 200, 400),                        // SETWINDOWEXT (y, x)
            WmfRecord(0x0104, 11),                              // SETROP2 R2_NOP
            WmfRecord(0x041B, 200, 400, 0, 0),                  // RECTANGLE frame Word does not draw
            WmfRecord(0x0104, 13),                              // SETROP2 R2_COPYPEN
            WmfRecord(0x0324, 3, 0, 0, 400, 0, 200, 200)        // POLYGON
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildPlaceableWmf(0, 0, 400, 200, 1440, records), out byte[] svg));
        XElement path = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "path"));
        Assert.Equal("M0 0L400 0L200 200Z", (string?)path.Attribute("d"));
    }

    [Fact]
    public void MetafileSvgConverterCarriesDecodableBitmapsAsPngAndLeavesOthersOut() {
        static XDocument Convert(byte[]? pixels) {
            var records = new List<byte[]> {
                StretchDibRecord(10, 10, 20, 10, pixels),
                EmfRecord(43, 10, 10, 90, 90)                   // RECTANGLE after the bitmap
            };
            Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
            XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
            Assert.StartsWith("M10 10", (string?)Assert.Single(document.Descendants(SvgNamespace + "path")).Attribute("d"));
            return document;
        }

        XElement image = Assert.Single(Convert(null).Descendants(SvgNamespace + "image"));
        Assert.StartsWith("data:image/png;base64,", (string?)image.Attribute("href"));
        Assert.Empty(Convert(new byte[] { 1, 2, 3 }).Descendants(SvgNamespace + "image"));
    }

    [Fact]
    public void MetafileSvgConverterIntersectsClipsAsNestedGroupsTheSvgReaderAccepts() {
        var records = new List<byte[]> {
            EmfRecord(30, 0, 0, 60, 60),                        // INTERSECTCLIPRECT
            EmfRecord(59),                                      // BEGINPATH
            EmfRecord(27, 10, 10),                              // MOVETOEX
            EmfRecord(54, 90, 10),                              // LINETO
            EmfRecord(54, 50, 90),                              // LINETO
            EmfRecord(61),                                      // CLOSEFIGURE
            EmfRecord(60),                                      // ENDPATH
            EmfRecord(67, 1),                                   // SELECTCLIPPATH RGN_AND
            EmfRecord(43, 0, 0, 100, 100)                       // RECTANGLE
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        Assert.Equal(2, document.Descendants(SvgNamespace + "g").Count(group => group.Attribute("clip-path") != null));
        Assert.DoesNotContain(document.Descendants(SvgNamespace + "clipPath"), clip => clip.Attribute("clip-path") != null);
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
        Assert.NotNull(drawing);
    }

    [Fact]
    public void MetafileSvgConverterStartsALinePathAtTheCurrentPosition() {
        var records = new List<byte[]> {
            EmfRecord(27, 10, 20),                              // MOVETOEX before the path bracket
            EmfRecord(59),                                      // BEGINPATH
            EmfRecord(54, 50, 20),                              // LINETO
            EmfRecord(60),                                      // ENDPATH
            EmfRecord(64, 0, 0, 100, 100)                       // STROKEPATH
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XElement path = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "path"));
        Assert.Equal("M10 20L50 20", (string?)path.Attribute("d"));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out _, out _));
    }

    [Fact]
    public void MetafileSvgConverterDecodesAnsiTextWithTheFontCharacterSet() {
        var font = new byte[104];
        WriteInt32LittleEndian(font, 0, 82);                    // EXTCREATEFONTINDIRECTW
        WriteInt32LittleEndian(font, 4, font.Length);
        WriteInt32LittleEndian(font, 8, 1);
        WriteInt32LittleEndian(font, 12, -20);
        font[12 + 23] = 204;                                    // RUSSIAN_CHARSET
        var text = new byte[80];
        WriteInt32LittleEndian(text, 0, 83);                    // EXTTEXTOUTA
        WriteInt32LittleEndian(text, 4, text.Length);
        WriteInt32LittleEndian(text, 24, 1);
        WriteInt32LittleEndian(text, 36, 10);
        WriteInt32LittleEndian(text, 40, 50);
        WriteInt32LittleEndian(text, 44, 1);
        WriteInt32LittleEndian(text, 48, 76);
        text[76] = 0xC0;                                        // Cyrillic capital A in Windows-1251
        var records = new List<byte[]> { font, EmfRecord(37, 1), text };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XElement label = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "text"));
        Assert.Equal("А", label.Value);
    }

    [Fact]
    public void MetafileSvgConverterLeavesOutABitmapWithAnUnrepresentableHeight() {
        byte[] info = new byte[40];
        WriteInt32LittleEndian(info, 0, 40);
        WriteInt32LittleEndian(info, 4, 1);
        WriteInt32LittleEndian(info, 8, int.MinValue);
        WriteUInt16LittleEndian(info, 12, 1);
        WriteUInt16LittleEndian(info, 14, 24);
        var record = new byte[80 + info.Length + 4];
        WriteInt32LittleEndian(record, 0, 81);                  // EMR_STRETCHDIBITS
        WriteInt32LittleEndian(record, 4, record.Length);
        WriteInt32LittleEndian(record, 48, 80);
        WriteInt32LittleEndian(record, 52, info.Length);
        WriteInt32LittleEndian(record, 56, 80 + info.Length);
        WriteInt32LittleEndian(record, 60, 4);
        WriteInt32LittleEndian(record, 68, 0x00CC0020);
        WriteInt32LittleEndian(record, 72, 10);
        WriteInt32LittleEndian(record, 76, 10);
        Buffer.BlockCopy(info, 0, record, 80, info.Length);

        Assert.False(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { record }), out _));
    }

    [Fact]
    public void MetafileSvgConverterClipsAPathWithTheSelectedPolygonFillMode() {
        string Clip(int fillMode) {
            var records = new List<byte[]> {
                EmfRecord(19, fillMode),                        // SETPOLYFILLMODE
                EmfRecord(59),                                  // BEGINPATH
                EmfRecord(43, 0, 0, 100, 100),                  // RECTANGLE
                EmfRecord(43, 25, 25, 75, 75),                  // RECTANGLE with the same winding
                EmfRecord(60),                                  // ENDPATH
                EmfRecord(67, 5),                               // SELECTCLIPPATH RGN_COPY
                EmfRecord(43, 0, 0, 100, 100)                   // RECTANGLE
            };
            Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
            XElement clip = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "clipPath"));
            return (string?)clip.Element(SvgNamespace + "path")!.Attribute("clip-rule") ?? "nonzero";
        }

        Assert.Equal("evenodd", Clip(1));                       // ALTERNATE
        Assert.Equal("nonzero", Clip(2));                       // WINDING
    }

    [Fact]
    public void MetafileSvgConverterClipsTextToItsRectangleOnlyForThatRecord() {
        byte[] clipped = EmfText("Label", 10, 10);
        WriteInt32LittleEndian(clipped, 52, 0x4);               // ETO_CLIPPED
        WriteInt32LittleEndian(clipped, 56, 10);
        WriteInt32LittleEndian(clipped, 60, 10);
        WriteInt32LittleEndian(clipped, 64, 30);
        WriteInt32LittleEndian(clipped, 68, 20);
        var records = new List<byte[]> { clipped, EmfText("Free", 10, 50) };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XElement[] texts = XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "text").ToArray();
        Assert.Equal(2, texts.Length);
        Assert.Equal("Label", texts[0].Value);
        Assert.NotNull(texts[0].Parent?.Attribute("clip-path"));
        Assert.Null(texts[1].Parent?.Attribute("clip-path"));
    }

    [Fact]
    public void MetafileSvgConverterAdvancesTheCurrentPositionAfterTextWithoutAdvances() {
        var records = new List<byte[]> {
            EmfRecord(22, 1),                                   // SETTEXTALIGN TA_UPDATECP
            EmfRecord(27, 10, 10),                              // MOVETOEX
            EmfText("AB", 0, 0),
            EmfText("CD", 0, 0)
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        double[] starts = XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "text")
            .Select(text => double.Parse((string)text.Attribute("x")!, CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(2, starts.Length);
        Assert.Equal(10, starts[0]);
        Assert.True(starts[1] > starts[0]);
    }

    [Theory]
    [InlineData(12)]
    [InlineData(0)]
    public void MetafileSvgConverterAdvancesAndPaintsTheBackgroundOfSpaceOnlyText(int advance) {
        // EXTTEXTOUTW " " with an explicit advance; an explicit zero leaves the position where it was.
        var space = new byte[84];
        WriteInt32LittleEndian(space, 0, 84);
        WriteInt32LittleEndian(space, 4, space.Length);
        WriteInt32LittleEndian(space, 24, 1);
        WriteInt32LittleEndian(space, 44, 1);
        WriteInt32LittleEndian(space, 48, 76);
        WriteInt32LittleEndian(space, 72, 80);
        WriteUInt16LittleEndian(space, 76, ' ');
        WriteInt32LittleEndian(space, 80, advance);
        var records = new List<byte[]> {
            EmfRecord(22, 1),                                   // SETTEXTALIGN TA_UPDATECP
            EmfRecord(27, 10, 10),                              // MOVETOEX
            space,
            EmfText("Label", 0, 0)
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        XElement label = Assert.Single(document.Descendants(SvgNamespace + "text"));
        Assert.Equal((10 + advance).ToString(CultureInfo.InvariantCulture), (string?)label.Attribute("x"));
        if (advance == 0) return;
        XElement background = document.Descendants(SvgNamespace + "rect").First();
        Assert.Equal("10", (string?)background.Attribute("x"));
        Assert.Equal("12", (string?)background.Attribute("width"));
    }

    [Fact]
    public void MetafileSvgConverterDrawsUnderlineAndStrikeoutAsShapesTheSvgReaderKeeps() {
        // EXTCREATEFONTINDIRECTW: object 1, height -20, underline and strikeout set, empty face name.
        var font = new List<int> { 1, -20, 0, 0, 0, 400, (1 << 8) | (1 << 16) };
        font.AddRange(new int[16]);
        var records = new List<byte[]> {
            EmfRecord(82, font.ToArray()),
            EmfRecord(37, 1),                                   // SELECTOBJECT
            EmfRecord(18, 1),                                   // SETBKMODE TRANSPARENT
            EmfText("Struck", 10, 10)
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        Assert.DoesNotContain(document.Descendants(SvgNamespace + "text"), text => text.Attribute("text-decoration") != null);
        Assert.Equal(2, document.Descendants(SvgNamespace + "rect").Count());
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
        Assert.NotNull(drawing);
    }

    [Fact]
    public void MetafileSvgConverterRotatesABitmapByAQuarterTurnWithoutMirroringIt() {
        static int Bits(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
        // SETWORLDTRANSFORM (x, y) -> (100 - y, x).
        byte[] transform = EmfRecord(35, Bits(0), Bits(1), Bits(-1), Bits(0), Bits(100), Bits(0));

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { transform, StretchDibRecord(10, 10, 20, 10) }),
            out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        XElement image = Assert.Single(document.Descendants(SvgNamespace + "image"));
        Assert.Equal("matrix(0 1 -1 0 90 10)", (string?)image.Attribute("transform"));
        Assert.Equal("20", (string?)image.Attribute("width"));
        Assert.Equal("10", (string?)image.Attribute("height"));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
    }

    [Fact]
    public void MetafileSvgConverterKeepsAWideRotatedBitmapWithinTheSvgReaderTransformLimits() {
        static int Bits(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
        // SETWORLDTRANSFORM (x, y) -> (1300 - y, x), then a 1,200-unit-wide blit.
        byte[] transform = EmfRecord(35, Bits(0), Bits(1), Bits(-1), Bits(0), Bits(1300), Bits(0));

        // A 650-millimetre frame on a two-pixels-per-millimetre device keeps the page within the reader's viewport limits.
        byte[] emf = BuildEmf(650, 650, new List<byte[]> { transform, StretchDibRecord(10, 10, 1200, 600) });
        WriteInt32LittleEndian(emf, 80, 50);
        WriteInt32LittleEndian(emf, 84, 50);

        Assert.True(OfficeMetafileSvgConverter.TryConvert(emf, out byte[] svg));
        XElement image = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "image"));
        Assert.Equal("923.077", (string?)image.Attribute("width"));         // The 1,300 units of the page become 1,000.
        Assert.Equal("matrix(0 1 -1 0 992.308 7.692)", (string?)image.Attribute("transform"));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
    }

    [Theory]
    [InlineData(10, 5)]
    [InlineData(-100, 150)]                                     // Starts above the picture and comes down into it.
    public void MetafileSvgConverterStaggersCharactersByTheirVerticalAdvances(int top, int rise) {
        // EXTTEXTOUTW "AB" with ETO_PDY advances (10, rise) and (10, 0).
        var record = new byte[96];
        WriteInt32LittleEndian(record, 0, 84);
        WriteInt32LittleEndian(record, 4, record.Length);
        WriteInt32LittleEndian(record, 24, 1);
        WriteInt32LittleEndian(record, 36, 10);
        WriteInt32LittleEndian(record, 40, top);
        WriteInt32LittleEndian(record, 44, 2);
        WriteInt32LittleEndian(record, 48, 76);
        WriteInt32LittleEndian(record, 52, 0x2000);
        WriteInt32LittleEndian(record, 72, 80);
        WriteUInt16LittleEndian(record, 76, 'A');
        WriteUInt16LittleEndian(record, 78, 'B');
        WriteInt32LittleEndian(record, 80, 10);
        WriteInt32LittleEndian(record, 84, rise);
        WriteInt32LittleEndian(record, 88, 10);

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { record }), out byte[] svg));
        XElement text = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "text"));
        double[] rows = ((string)text.Attribute("y")!).Split(' ').Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(2, rows.Length);
        Assert.Equal(rise, rows[1] - rows[0], 6);
    }

    [Fact]
    public void MetafileSvgConverterPaintsTextBackgroundsOnlyInOpaqueMode() {
        int Backgrounds(int mode) {
            var records = new List<byte[]> { EmfRecord(18, mode), EmfText("Label", 10, 10) };
            Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
            XElement[] elements = XDocument.Parse(Encoding.UTF8.GetString(svg)).Root!.Elements().ToArray();
            Assert.Equal("text", elements.Last().Name.LocalName);
            return elements.Count(element => element.Name.LocalName == "rect");
        }

        Assert.Equal(1, Backgrounds(2));                        // OPAQUE
        Assert.Equal(0, Backgrounds(1));                        // TRANSPARENT
    }

    [Fact]
    public void MetafileSvgConverterDropsAnAbortedPathAndDrawsTheShapesAfterIt() {
        var records = new List<byte[]> {
            EmfRecord(59),                                      // BEGINPATH
            EmfRecord(43, 0, 0, 50, 50),                        // RECTANGLE into the path
            EmfRecord(68),                                      // ABORTPATH
            EmfRecord(43, 10, 10, 90, 90)                       // RECTANGLE
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XElement path = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "path"));
        Assert.StartsWith("M10 10", (string?)path.Attribute("d"));
    }

    [Fact]
    public void MetafileSvgConverterLeavesOutAnUnreadableCompressedBitmapAndKeepsTheShapes() {
        var records = new List<byte[]> {
            StretchDibRecord(10, 10, 20, 10, new byte[] { 1, 2, 3, 4 }, compression: 4),  // BI_JPEG with no JPEG inside
            EmfRecord(43, 10, 10, 90, 90)                                                 // RECTANGLE
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        Assert.DoesNotContain("data:image", Encoding.UTF8.GetString(svg));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
        Assert.NotNull(drawing);
    }

    [Fact]
    public void MetafileSvgConverterLeavesOutAPngBitmapWhoseScanlinesEndEarlyAndKeepsTheShapes() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 1, OfficeColor.SteelBlue));
        int idatOffset = FindPngChunk(png, "IDAT");
        int idatLength = ReadBigEndianInt32(png, idatOffset);
        // Valid chunks whose image data holds the filter byte and one pixel of a two-pixel row.
        byte[] idat = CreatePngChunk("IDAT", OfficeZlibCodec.Compress(new byte[] { 0, 1, 2, 3, 255 }));
        var truncated = new MemoryStream();
        truncated.Write(png, 0, idatOffset);
        truncated.Write(idat, 0, idat.Length);
        truncated.Write(png, idatOffset + idatLength + 12, png.Length - idatOffset - idatLength - 12);
        byte[] payload = truncated.ToArray();
        Assert.True(OfficeImageReader.TryIdentifyByContent(payload, null, out OfficeImageInfo? info));
        Assert.Equal(OfficeImageFormat.Png, info!.Format);

        var records = new List<byte[]> {
            StretchDibRecord(10, 10, 20, 10, payload, compression: 5),   // BI_PNG
            EmfRecord(43, 10, 10, 90, 90)                                // RECTANGLE
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        Assert.Empty(document.Descendants(SvgNamespace + "image"));
        Assert.Single(document.Descendants(SvgNamespace + "path"));
    }

    [Fact]
    public void MetafileSvgConverterStopsDecodingBitmapsPastTheTotalOfOnePicture() {
        // A small PNG that declares 49 million pixels, repeated by several records of the same picture.
        byte[] repeated = OversizedBitmapRecord();

        (int Images, bool OverLimit) Convert(int copies) {
            var records = Enumerable.Repeat(repeated, copies).ToList();
            records.Add(StretchDibRecord(10, 10, 20, 10));
            records.Add(EmfRecord(43, 10, 10, 90, 90));                  // RECTANGLE
            Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg, out bool complete));
            XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
            Assert.Single(document.Descendants(SvgNamespace + "path"));
            Assert.False(complete);
            return (document.Descendants(SvgNamespace + "image").Count(), document.Root!.Attribute("data-omitted")!.Value.Contains("size limit"));
        }

        // The ninth bitmap goes past the total and is not decoded; the small one after it still fits.
        Assert.Equal((1, false), Convert(1));
        Assert.Equal((1, true), Convert(9));
    }

    [Fact]
    public void MetafileSvgConverterGivesANewWmfObjectTheLowestFreedIndex() {
        var records = new List<byte[]> {
            WmfRecord(0x020B, 0, 0),                            // SETWINDOWORG
            WmfRecord(0x020C, 200, 400),                        // SETWINDOWEXT (y, x)
            WmfRecord(0x02FC, 0, 0x00FF, 0x0000, 0),            // CREATEBRUSHINDIRECT red -> 0
            WmfRecord(0x02FC, 0, 0xFF00, 0x0000, 0),            // CREATEBRUSHINDIRECT green -> 1
            WmfRecord(0x02FC, 0, 0x0000, 0x00FF, 0),            // CREATEBRUSHINDIRECT blue -> 2
            WmfRecord(0x01F0, 1),                               // DELETEOBJECT 1
            WmfRecord(0x01F0, 0),                               // DELETEOBJECT 0
            WmfRecord(0x02FC, 0, 0xFFFF, 0x0000, 0),            // CREATEBRUSHINDIRECT yellow -> 0
            WmfRecord(0x02FC, 0, 0xFFFF, 0x00FF, 0),            // CREATEBRUSHINDIRECT white -> 1
            WmfRecord(0x02FC, 0, 0x00FF, 0x00FF, 0),            // CREATEBRUSHINDIRECT magenta -> 3
            WmfRecord(0x012D, 0),                               // SELECTOBJECT 0
            WmfRecord(0x0324, 3, 0, 0, 100, 0, 50, 50),         // POLYGON
            WmfRecord(0x012D, 1),                               // SELECTOBJECT 1
            WmfRecord(0x0324, 3, 100, 0, 200, 0, 150, 50),      // POLYGON
            WmfRecord(0x012D, 3),                               // SELECTOBJECT 3
            WmfRecord(0x0324, 3, 200, 0, 300, 0, 250, 50)       // POLYGON
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildPlaceableWmf(0, 0, 400, 200, 1440, records, objects: 4), out byte[] svg));
        string[] fills = XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "path")
            .Select(path => (string?)path.Attribute("fill") ?? string.Empty).ToArray();
        Assert.Equal(new[] { "#ffff00", "#ffffff", "#ff00ff" }, fills);
    }

    [Fact]
    public void MetafileSvgConverterBoundsNestedClipIntersections() {
        var records = new List<byte[]>();
        for (int index = 0; index < 100; index++) {
            records.Add(EmfRecord(59));                         // BEGINPATH
            records.Add(EmfRecord(27, 0, 0));                   // MOVETOEX
            records.Add(EmfRecord(54, 100, 0));                 // LINETO
            records.Add(EmfRecord(54, index, 100));             // LINETO, a different triangle each time
            records.Add(EmfRecord(61));                         // CLOSEFIGURE
            records.Add(EmfRecord(60));                         // ENDPATH
            records.Add(EmfRecord(67, 1));                      // SELECTCLIPPATH RGN_AND
        }
        records.Add(EmfRecord(43, 0, 0, 100, 100));             // RECTANGLE

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        Assert.Equal(63, document.Descendants(SvgNamespace + "g").Count(group => group.Attribute("clip-path") != null));
        Assert.Equal(63, document.Descendants(SvgNamespace + "clipPath").Count());
        Assert.Single(document.Descendants(SvgNamespace + "path").Where(path => path.Parent?.Name != SvgNamespace + "clipPath"));
    }

    [Fact]
    public void MetafileSvgConverterKeepsACroppedRotatedBitmapUnderTheMaximumClipDepthReadable() {
        static int Bits(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
        var records = new List<byte[]>();
        for (int index = 0; index < 100; index++) {
            records.Add(EmfRecord(59));                         // BEGINPATH
            records.Add(EmfRecord(27, 0, 0));                   // MOVETOEX
            records.Add(EmfRecord(54, 100, 0));                 // LINETO
            records.Add(EmfRecord(54, index, 100));             // LINETO, a different triangle each time
            records.Add(EmfRecord(61));                         // CLOSEFIGURE
            records.Add(EmfRecord(60));                         // ENDPATH
            records.Add(EmfRecord(67, 1));                      // SELECTCLIPPATH RGN_AND
        }
        records.Add(EmfRecord(35, Bits(0), Bits(1), Bits(-1), Bits(0), Bits(100), Bits(0)));   // SETWORLDTRANSFORM quarter turn
        byte[] cropped = StretchDibRecord(10, 10, 20, 10);
        WriteInt32LittleEndian(cropped, 40, 1);                 // source width: the left pixel only
        records.Add(cropped);

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        XElement image = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "image"));
        Assert.Equal("svg", image.Parent?.Name.LocalName);
        Assert.Equal(65, image.Ancestors().Count());            // root, 63 clip groups, the crop viewport
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
    }

    [Fact]
    public void MetafileSvgConverterKeepsAShearedClipAsAPathInsteadOfItsBoundingBox() {
        static int Bits(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
        var records = new List<byte[]> {
            EmfRecord(35, Bits(1), Bits(0), Bits(1), Bits(1), Bits(0), Bits(0)),   // SETWORLDTRANSFORM (x, y) -> (x + y, y)
            EmfRecord(30, 0, 0, 10, 10),                                            // INTERSECTCLIPRECT
            EmfRecord(30, 0, 0, 20, 10),                                            // INTERSECTCLIPRECT
            EmfRecord(43, 0, 0, 20, 10)                                             // RECTANGLE
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg));
        Assert.Equal(2, XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants(SvgNamespace + "g")
            .Count(group => group.Attribute("clip-path") != null));
    }

    [Fact]
    public void MetafileSvgConverterSkipsWmfRecordsShorterThanTheirParameters() {
        var records = new List<byte[]> {
            WmfRecord(0x020C),                                  // SETWINDOWEXT without parameters
            WmfRecord(0x020C, 200, 400),                        // SETWINDOWEXT (y, x)
            WmfRecord(0x0416),                                  // INTERSECTCLIPRECT without parameters
            WmfRecord(0x0324, 3, 0, 0, 400, 0, 200, 200)        // POLYGON
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildWmf(records), out byte[] svg));
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(svg));
        Assert.Equal("0 0 400 200", (string?)document.Root!.Attribute("viewBox"));
        Assert.Empty(document.Descendants(SvgNamespace + "clipPath"));
        Assert.Equal("M0 0L400 0L200 200Z", (string?)Assert.Single(document.Descendants(SvgNamespace + "path")).Attribute("d"));
    }

    [Fact]
    public void MetafileSvgConverterCancelsTheWmfWindowScan() {
        // Without a placeable header the scan for the window reads every record up to the first drawing.
        var records = new List<byte[]> {
            WmfRecord(0x020C, 200, 400)                         // SETWINDOWEXT (y, x)
        };
        for (int index = 0; index < 2048; index++) records.Add(WmfRecord(0x0102, 1));   // SETBKMODE
        byte[] wmf = BuildWmf(records);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => OfficeMetafileSvgConverter.TryConvert(wmf, out _, cancellation.Token));
    }

    [Fact]
    public void MetafileSvgConverterLeavesAMetafileWithoutDrawingRecordsUnconverted() {
        Assert.False(OfficeMetafileSvgConverter.TryConvert(BuildEmf(10, 10, new List<byte[]>()), out _));
        Assert.False(OfficeMetafileSvgConverter.TryConvert(Encoding.ASCII.GetBytes("<svg/>"), out _));
    }

    private static byte[] OversizedBitmapRecord() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 1, OfficeColor.SteelBlue));
        int headerOffset = FindPngChunk(png, "IHDR");
        byte[] header = png.Skip(headerOffset + 8).Take(ReadBigEndianInt32(png, headerOffset)).ToArray();
        header[2] = header[6] = 7000 >> 8;
        header[3] = header[7] = 7000 & 255;
        byte[] chunk = CreatePngChunk("IHDR", header);
        Buffer.BlockCopy(chunk, 0, png, headerOffset, chunk.Length);
        return StretchDibRecord(10, 10, 20, 10, png, compression: 5);
    }

    // EMR_STRETCHDIBITS of a 2x1 24-bit bottom-up DIB with one red and one blue pixel.
    private static byte[] StretchDibRecord(int x, int y, int width, int height, byte[]? pixels = null, int compression = 0) {
        byte[] info = new byte[40];
        WriteInt32LittleEndian(info, 0, 40);
        WriteInt32LittleEndian(info, 4, 2);
        WriteInt32LittleEndian(info, 8, 1);
        WriteUInt16LittleEndian(info, 12, 1);
        WriteUInt16LittleEndian(info, 14, 24);
        WriteInt32LittleEndian(info, 16, compression);
        pixels ??= new byte[] { 0, 0, 255, 255, 0, 0, 0, 0 };
        var record = new byte[80 + info.Length + pixels.Length];
        WriteInt32LittleEndian(record, 0, 81);
        WriteInt32LittleEndian(record, 4, record.Length);
        WriteInt32LittleEndian(record, 24, x);
        WriteInt32LittleEndian(record, 28, y);
        WriteInt32LittleEndian(record, 40, 2);                  // source width, height
        WriteInt32LittleEndian(record, 44, 1);
        WriteInt32LittleEndian(record, 48, 80);                 // header offset and size
        WriteInt32LittleEndian(record, 52, info.Length);
        WriteInt32LittleEndian(record, 56, 80 + info.Length);   // bits offset and size
        WriteInt32LittleEndian(record, 60, pixels.Length);
        WriteInt32LittleEndian(record, 68, 0x00CC0020);         // SRCCOPY
        WriteInt32LittleEndian(record, 72, width);
        WriteInt32LittleEndian(record, 76, height);
        Buffer.BlockCopy(info, 0, record, 80, info.Length);
        Buffer.BlockCopy(pixels, 0, record, 80 + info.Length, pixels.Length);
        return record;
    }

    private static byte[] EmfRecord(int type, params int[] values) {
        var record = new byte[8 + values.Length * 4];
        WriteInt32LittleEndian(record, 0, type);
        WriteInt32LittleEndian(record, 4, record.Length);
        for (int index = 0; index < values.Length; index++) WriteInt32LittleEndian(record, 8 + index * 4, values[index]);
        return record;
    }

    private static byte[] EmfText(string text, int x, int y) {
        int stringOffset = 76;
        int size = stringOffset + (text.Length * 2 + 3) / 4 * 4;
        var record = new byte[size];
        WriteInt32LittleEndian(record, 0, 84);
        WriteInt32LittleEndian(record, 4, size);
        WriteInt32LittleEndian(record, 24, 1);
        WriteInt32LittleEndian(record, 36, x);
        WriteInt32LittleEndian(record, 40, y);
        WriteInt32LittleEndian(record, 44, text.Length);
        WriteInt32LittleEndian(record, 48, stringOffset);
        for (int index = 0; index < text.Length; index++) WriteUInt16LittleEndian(record, stringOffset + index * 2, text[index]);
        return record;
    }

    private static byte[] BuildEmf(int width, int height, List<byte[]> records) {
        byte[] header = CreateCompleteEmf(width, height);
        Array.Resize(ref header, 88);
        // A 100-pixel, 100-millimeter reference device keeps one device pixel per millimeter.
        WriteInt32LittleEndian(header, 24, 0);
        WriteInt32LittleEndian(header, 28, 0);
        WriteInt32LittleEndian(header, 32, width * 100);
        WriteInt32LittleEndian(header, 36, height * 100);
        WriteInt32LittleEndian(header, 72, 100);
        WriteInt32LittleEndian(header, 76, 100);
        WriteInt32LittleEndian(header, 80, 100);
        WriteInt32LittleEndian(header, 84, 100);
        var stream = new MemoryStream();
        stream.Write(header, 0, header.Length);
        foreach (byte[] record in records) stream.Write(record, 0, record.Length);
        byte[] eof = EmfRecord(14, 0, 16, 20);
        stream.Write(eof, 0, eof.Length);
        byte[] emf = stream.ToArray();
        WriteInt32LittleEndian(emf, 48, emf.Length);
        WriteInt32LittleEndian(emf, 52, records.Count + 2);
        return emf;
    }

    private static byte[] WmfRecord(int function, params int[] words) {
        var record = new byte[6 + words.Length * 2];
        WriteInt32LittleEndian(record, 0, record.Length / 2);
        WriteUInt16LittleEndian(record, 4, (ushort)function);
        for (int index = 0; index < words.Length; index++) WriteUInt16LittleEndian(record, 6 + index * 2, unchecked((ushort)words[index]));
        return record;
    }

    private static byte[] BuildPlaceableWmf(int left, int top, int right, int bottom, int unitsPerInch, List<byte[]> records, int objects = 1) {
        var placeable = new byte[22];
        WriteInt32LittleEndian(placeable, 0, unchecked((int)0x9AC6CDD7));
        WriteUInt16LittleEndian(placeable, 6, (ushort)left);
        WriteUInt16LittleEndian(placeable, 8, (ushort)top);
        WriteUInt16LittleEndian(placeable, 10, (ushort)right);
        WriteUInt16LittleEndian(placeable, 12, (ushort)bottom);
        WriteUInt16LittleEndian(placeable, 14, (ushort)unitsPerInch);
        int checksum = 0;
        for (int offset = 0; offset < 20; offset += 2) checksum ^= placeable[offset] | placeable[offset + 1] << 8;
        WriteUInt16LittleEndian(placeable, 20, (ushort)checksum);
        byte[] standard = BuildWmf(records, objects);
        var wmf = new byte[placeable.Length + standard.Length];
        Buffer.BlockCopy(placeable, 0, wmf, 0, placeable.Length);
        Buffer.BlockCopy(standard, 0, wmf, placeable.Length, standard.Length);
        AssertIdentifiedAsWmf(wmf);
        return wmf;
    }

    private static byte[] BuildWmf(List<byte[]> records, int objects = 1) {
        var stream = new MemoryStream();
        var header = new byte[18];
        WriteUInt16LittleEndian(header, 0, 1);
        WriteUInt16LittleEndian(header, 2, 9);
        WriteUInt16LittleEndian(header, 4, 0x0300);
        WriteUInt16LittleEndian(header, 10, (ushort)objects);
        stream.Write(header, 0, header.Length);
        byte[] eof = WmfRecord(0);
        int largest = eof.Length;
        foreach (byte[] record in records) {
            stream.Write(record, 0, record.Length);
            largest = Math.Max(largest, record.Length);
        }
        stream.Write(eof, 0, eof.Length);
        byte[] wmf = stream.ToArray();
        WriteInt32LittleEndian(wmf, 6, wmf.Length / 2);         // file size in words
        WriteInt32LittleEndian(wmf, 12, largest / 2);           // largest record in words
        AssertIdentifiedAsWmf(wmf);
        return wmf;
    }

    private static void AssertIdentifiedAsWmf(byte[] wmf) {
        Assert.True(OfficeImageReader.TryIdentifyByContent(wmf, null, out OfficeImageInfo? info));
        Assert.Equal(OfficeImageFormat.Wmf, info!.Format);
    }
}
