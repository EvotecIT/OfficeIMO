using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    // A red ellipse with a black outline that fills the 100 by 100 millimeter picture.
    private static List<byte[]> RedEllipse() => new() {
        EmfRecord(39, 1, 0, 0x0000FF, 0),       // CREATEBRUSHINDIRECT
        EmfRecord(37, 1),                       // SELECTOBJECT
        EmfRecord(42, 0, 0, 100, 100)           // ELLIPSE
    };

    private static readonly byte[] InvertRegion = EmfRecord(73, 0, 0, 10, 10, 0); // INVERTRGN has no SVG counterpart.

    [Fact]
    public void MetafilesDecodeAsImagesWithinThePixelLimit() {
        byte[] emf = BuildEmf(100, 100, RedEllipse());
        byte[] wmf = BuildPlaceableWmf(0, 0, 400, 200, 100, new List<byte[]> {
            WmfRecord(0x02FC, 0, 0x00FF, 0, 0),                                // CREATEBRUSHINDIRECT red
            WmfRecord(0x012D, 0),                                              // SELECTOBJECT
            WmfRecord(0x0418, 200, 400, 0, 0)                                  // ELLIPSE
        });

        Assert.True(OfficeRasterImageDecoder.TryDecode(emf, null, out OfficeRasterImage? drawn, out OfficeRasterDecodeInfo info));
        Assert.Equal(OfficeImageFormat.Emf, info.Format);
        Assert.Null(info.Diagnostic);
        Assert.InRange(drawn!.Width, 755, 757);                                // 100 mm at 192 dpi
        Assert.Equal(OfficeColor.Red, drawn.GetPixel(drawn.Width / 2, drawn.Height / 2));
        Assert.Equal(0, drawn.GetPixel(2, 2).A);

        var limited = new OfficeRasterDecodeOptions { MaxDecodedPixels = 5000 };
        Assert.True(OfficeRasterImageDecoder.TryDecode(wmf, limited, out OfficeRasterImage? small, out info));
        Assert.Equal(OfficeImageFormat.Wmf, info.Format);
        Assert.True((long)small!.Width * small.Height <= 5000);
        Assert.Equal(2D, small.Width / (double)small.Height, 1);
        Assert.Equal(OfficeColor.Red, small.GetPixel(small.Width / 2, small.Height / 2));

        Assert.False(OfficeRasterImageDecoder.TryDecode(emf, new OfficeRasterDecodeOptions { FrameIndex = 1 }, out _, out info));
        Assert.Equal(OfficeRasterDecodeFailure.FrameSelectionOutOfRange, info.Failure);
        Assert.False(OfficeRasterImageDecoder.TryDecode(BuildEmf(10, 10, new List<byte[]>()), null, out _, out info));
        Assert.NotNull(info.Diagnostic);
    }

    [Fact]
    public void PlacedMetafileIsDrawnAtItsTargetSizeAndEmbeddedInSvgAsVectors() {
        // One hairline-free half of the picture: its edge stays sharp however large the picture is placed.
        byte[] emf = BuildEmf(1, 1, new List<byte[]> { EmfRecord(39, 1, 0, 0x0000FF, 0), EmfRecord(37, 1), EmfRecord(37, unchecked((int)0x80000008)), EmfRecord(43, 0, 0, 1, 1) });
        var drawing = new OfficeDrawing(400, 400);
        drawing.AddImage(emf, "image/x-emf", new OfficeImageProjection(new OfficeImagePlacement(100, 100, 200, 200)));

        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { Background = OfficeColor.White });
        Assert.Equal(OfficeColor.White, image.GetPixel(98, 200));
        Assert.Equal(OfficeColor.Red, image.GetPixel(102, 200));

        string svg = Encoding.UTF8.GetString(OfficeDrawingSvgExporter.ToSvgBytes(drawing));
        Assert.Contains("data:image/svg+xml;base64,", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void MetafileWithARecordThatCannotBeDrawnIsReportedOnceOrLeftToTheCallerCodec() {
        List<byte[]> records = RedEllipse();
        records.Add(InvertRegion);
        records.Add(InvertRegion);
        byte[] emf = BuildEmf(100, 100, records);
        var drawing = new OfficeDrawing(50, 50);
        drawing.AddImage(emf, "image/x-emf", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 50, 50)));

        var diagnostics = new List<OfficeDiagnostic>();
        OfficeRasterImage builtIn = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { DiagnosticSink = diagnostics });
        Assert.Equal(OfficeColor.Red, builtIn.GetPixel(25, 25));
        OfficeDiagnostic missing = Assert.Single(diagnostics);
        Assert.Equal(OfficeConversionLossKind.Omission, missing.LossKind);
        Assert.Contains("INVERTRGN", missing.Message, StringComparison.Ordinal);

        OfficeRasterImage byCodec = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { ImageCodec = new BlueMetafileCodec() });
        Assert.Equal(OfficeColor.Blue, byCodec.GetPixel(25, 25));
        // A picture the converter draws completely needs no codec.
        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, RedEllipse()), new OfficeRasterDecodeOptions { ImageCodec = new BlueMetafileCodec() }, out OfficeRasterImage? complete, out _));
        Assert.Equal(OfficeColor.Red, complete!.GetPixel(complete.Width / 2, complete.Height / 2));
    }

    [Fact]
    public void SymbolFontCodesAreWrittenAsTheCharactersTheyStandFor() {
        byte[] wmf = BuildPlaceableWmf(0, 0, 400, 200, 1440, new List<byte[]> {
            // CREATEFONTINDIRECT: 40 units high, normal weight, symbol character set, face "Symbol"
            WmfRecord(0x02FB, -40, 0, 0, 0, 400, 0, 0x0200, 0, 0, 0x7953, 0x626D, 0x6C6F, 0),
            WmfRecord(0x012D, 0),                                              // SELECTOBJECT
            WmfRecord(0x0521, 1, 0x0061, 100, 50),                             // TEXTOUT code 0x61
            WmfRecord(0x0521, 1, 0x00B4, 100, 150)                             // TEXTOUT code 0xB4
        });

        Assert.True(OfficeMetafileSvgConverter.TryConvert(wmf, out byte[] svg));

        List<XElement> texts = XDocument.Load(new MemoryStream(svg)).Descendants().Where(element => element.Name.LocalName == "text").ToList();
        Assert.Equal(new[] { "α", "×" }, texts.Select(text => text.Value));
        // The multiplication sign has the code of a dot in a Symbol font, so another family has to draw it.
        Assert.Equal("Symbol", (string?)texts[0].Attribute("font-family"));
        Assert.NotEqual("Symbol", (string?)texts[1].Attribute("font-family"));
    }

    [Fact]
    public void EmfPlusRecordsAreDrawnWhenTheFileHasNoEmfRecordsToFallBackTo() {
        // EmfPlusHeader, then EmfPlusFillRects with a solid blue brush over the picture, then EmfPlusEndOfFile.
        byte[] plus = PlusRecord(0x4001, 1, unchecked((int)0xDBC01002), 1, 96, 96)
            .Concat(PlusRecord(0x400A, 0x8000, unchecked((int)0xFF0000FF), 1, Single(0), Single(0), Single(100), Single(100)))
            .Concat(PlusRecord(0x4002, 0)).ToArray();
        var comment = new byte[16 + plus.Length];
        WriteInt32LittleEndian(comment, 0, 70);                                // EMR_COMMENT
        WriteInt32LittleEndian(comment, 4, comment.Length);
        WriteInt32LittleEndian(comment, 8, plus.Length + 4);
        WriteInt32LittleEndian(comment, 12, 0x2B464D45);                       // "EMF+"
        Buffer.BlockCopy(plus, 0, comment, 16, plus.Length);

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { comment }), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));
        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Blue, image!.GetPixel(10, 10));

        static int Single(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
        static byte[] PlusRecord(int type, int flags, params int[] values) {
            var record = new byte[12 + values.Length * 4];
            WriteUInt16LittleEndian(record, 0, (ushort)type);
            WriteUInt16LittleEndian(record, 2, (ushort)flags);
            WriteInt32LittleEndian(record, 4, record.Length);
            WriteInt32LittleEndian(record, 8, values.Length * 4);
            for (int index = 0; index < values.Length; index++) WriteInt32LittleEndian(record, 12 + index * 4, values[index]);
            return record;
        }
    }

    private sealed class BlueMetafileCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(4, 4, OfficeColor.Blue);
            return contentType == "image/x-emf";
        }
    }
}
