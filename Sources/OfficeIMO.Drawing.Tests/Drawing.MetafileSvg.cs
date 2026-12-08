using System.Text;
using System.Xml.Linq;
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
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, out OfficeDrawing? drawing, out _));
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
        // A 2x1 24-bit bottom-up DIB: one red and one blue pixel, rows padded to four bytes.
        byte[] info = new byte[40];
        WriteInt32LittleEndian(info, 0, 40);
        WriteInt32LittleEndian(info, 4, 2);
        WriteInt32LittleEndian(info, 8, 1);
        WriteUInt16LittleEndian(info, 12, 1);
        WriteUInt16LittleEndian(info, 14, 24);
        byte[] bits = { 0, 0, 255, 255, 0, 0, 0, 0 };
        byte[] unreadableBits = { 1, 2, 3 };

        string Convert(byte[] pixels) {
            var record = new byte[80 + info.Length + pixels.Length];
            WriteInt32LittleEndian(record, 0, 81);                       // EMR_STRETCHDIBITS
            WriteInt32LittleEndian(record, 4, record.Length);
            WriteInt32LittleEndian(record, 24, 10);                      // destination x, y
            WriteInt32LittleEndian(record, 28, 10);
            WriteInt32LittleEndian(record, 40, 2);                       // source width, height
            WriteInt32LittleEndian(record, 44, 1);
            WriteInt32LittleEndian(record, 48, 80);                      // header offset and size
            WriteInt32LittleEndian(record, 52, info.Length);
            WriteInt32LittleEndian(record, 56, 80 + info.Length);        // bits offset and size
            WriteInt32LittleEndian(record, 60, pixels.Length);
            WriteInt32LittleEndian(record, 68, 0x00CC0020);              // SRCCOPY
            WriteInt32LittleEndian(record, 72, 20);                      // destination width, height
            WriteInt32LittleEndian(record, 76, 10);
            Buffer.BlockCopy(info, 0, record, 80, info.Length);
            Buffer.BlockCopy(pixels, 0, record, 80 + info.Length, pixels.Length);
            return OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { record }), out byte[] svg)
                ? Encoding.UTF8.GetString(svg) : string.Empty;
        }

        Assert.Contains("data:image/png;base64,", Convert(bits));
        Assert.DoesNotContain("data:image", Convert(unreadableBits));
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
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, out OfficeDrawing? drawing, out _));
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
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, out _, out _));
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
    public void MetafileSvgConverterLeavesAMetafileWithoutDrawingRecordsUnconverted() {
        Assert.False(OfficeMetafileSvgConverter.TryConvert(BuildEmf(10, 10, new List<byte[]>()), out _));
        Assert.False(OfficeMetafileSvgConverter.TryConvert(Encoding.ASCII.GetBytes("<svg/>"), out _));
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

    private static byte[] BuildPlaceableWmf(int left, int top, int right, int bottom, int unitsPerInch, List<byte[]> records) {
        var stream = new MemoryStream();
        var placeable = new byte[22];
        WriteInt32LittleEndian(placeable, 0, unchecked((int)0x9AC6CDD7));
        WriteUInt16LittleEndian(placeable, 6, (ushort)left);
        WriteUInt16LittleEndian(placeable, 8, (ushort)top);
        WriteUInt16LittleEndian(placeable, 10, (ushort)right);
        WriteUInt16LittleEndian(placeable, 12, (ushort)bottom);
        WriteUInt16LittleEndian(placeable, 14, (ushort)unitsPerInch);
        stream.Write(placeable, 0, placeable.Length);
        var header = new byte[18];
        WriteUInt16LittleEndian(header, 0, 1);
        WriteUInt16LittleEndian(header, 2, 9);
        WriteUInt16LittleEndian(header, 4, 0x0300);
        WriteUInt16LittleEndian(header, 10, 1);
        stream.Write(header, 0, header.Length);
        foreach (byte[] record in records) stream.Write(record, 0, record.Length);
        byte[] eof = WmfRecord(0);
        stream.Write(eof, 0, eof.Length);
        return stream.ToArray();
    }
}
