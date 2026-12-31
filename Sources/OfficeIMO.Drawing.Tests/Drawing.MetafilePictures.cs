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

    private static readonly byte[] FloodFill = EmfRecord(53, 5, 5, 0, 0);         // EXTFLOODFILL has no SVG counterpart.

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
        records.Add(FloodFill);
        records.Add(FloodFill);
        byte[] emf = BuildEmf(100, 100, records);
        var drawing = new OfficeDrawing(50, 50);
        drawing.AddImage(emf, "image/x-emf", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 50, 50)));

        var diagnostics = new List<OfficeDiagnostic>();
        OfficeRasterImage builtIn = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { DiagnosticSink = diagnostics });
        Assert.Equal(OfficeColor.Red, builtIn.GetPixel(25, 25));
        OfficeDiagnostic missing = Assert.Single(diagnostics);
        Assert.Equal(OfficeConversionLossKind.Omission, missing.LossKind);
        Assert.Contains("EXTFLOODFILL", missing.Message, StringComparison.Ordinal);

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
        // EmfPlusFillRects with a solid blue brush over the picture, then EmfPlusEndOfFile.
        byte[] plus = PlusRecord(0x400A, 0x8000, unchecked((int)0xFF0000FF), 1, Single(0), Single(0), Single(100), Single(100))
            .Concat(PlusRecord(0x4002, 0)).ToArray();
        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));
        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Blue, image!.GetPixel(10, 10));
    }

    [Theory]
    [InlineData("stored path", "size limit")]
    [InlineData("stored region", "size limit")]
    [InlineData("stored gradient", "size limit")]
    [InlineData("pictures inside the picture", "size limit")]
    [InlineData("picture under a deep clip", "picture inside the picture")]
    [InlineData("mask larger than its bitmaps", "size limit")]
    [InlineData("open inversions", "size limit")]
    [InlineData("line ends", "size limit")]
    public void WorkThatASmallMetafileAsksForAgainAndAgainEndsWithAnOmission(string content, string omission) {
        var records = new List<byte[]> { EmfRecord(43, 10, 10, 90, 90) };      // RECTANGLE
        if (content == "stored path") {
            // One path of 50,000 points filled 20,000 times with a brush that shows nothing.
            const int Points = 50_000;
            byte[] path = Ints(unchecked((int)0xDBC01002), Points, 0x4000).Concat(new byte[Points * 4]).Concat(Enumerable.Repeat((byte)1, Points)).ToArray();
            var plus = new List<byte>(PlusRecord(0x4008, 0x0300, path));
            byte[] fill = PlusRecord(0x4014, 0x8000, Ints(0));
            for (int index = 0; index < 20_000; index++) plus.AddRange(fill);
            plus.AddRange(PlusRecord(0x400A, 0x8000, Ints(unchecked((int)0xFF0000FF), 1, Single(0), Single(0), Single(100), Single(100))));
            records = new List<byte[]> { PlusComment(plus.ToArray()) };
        } else if (content == "stored region") {
            // A balanced tree of 4,096 infinite regions, selected 200,000 times. It clips nothing.
            IEnumerable<int> Region(int depth) => depth == 0 ? new[] { 0x10000003 } : new[] { 1 }.Concat(Region(depth - 1)).Concat(Region(depth - 1));
            var plus = new List<byte>(PlusRecord(0x4008, 0x0400, Ints(new[] { unchecked((int)0xDBC01002), 8190 }.Concat(Region(12)).ToArray())));
            byte[] select = PlusRecord(0x4034, 0x0100);
            for (int index = 0; index < 200_000; index++) plus.AddRange(select);
            plus.AddRange(BlueRectangle(0, 0, 100, 100));
            records = new List<byte[]> { PlusComment(plus.ToArray()) };
        } else if (content == "stored gradient") {
            // Rectangles that each write the 20 colours of one gradient, which come out as the same definition.
            const int Colors = 20;
            int[] brush = new[] { unchecked((int)0xDBC01002), 4, 4, 0, Single(0), Single(0), Single(100), Single(100), 0, 0, 0, 0, Colors }
                .Concat(Enumerable.Range(0, Colors).Select(index => Single(index / (Colors - 1F)))).Concat(Enumerable.Range(0, Colors).Select(index => unchecked((int)0xFF000000) | index)).ToArray();
            int[] rectangles = Enumerable.Range(0, 250_000).SelectMany(_ => new[] { 0, 100 | 100 << 16 }).ToArray();
            records = new List<byte[]> { PlusComment(PlusRecord(0x4008, 0x0100, Ints(brush)).Concat(PlusRecord(0x400A, 0x4000, Ints(new[] { 0, 250_000 }.Concat(rectangles).ToArray()))).ToArray()) };
        } else if (content == "pictures inside the picture") {
            // Each of the nine pictures stays below the limit on its own.
            byte[] inner = BuildEmf(100, 100, new List<byte[]> { OversizedBitmapRecord(), EmfRecord(43, 10, 10, 90, 90) });
            byte[] image = PlusRecord(0x4008, 0x0500, Ints(unchecked((int)0xDBC01002), 2, 3, inner.Length).Concat(inner).ToArray());
            byte[] draw = PlusRecord(0x401A, 0, Ints(0, 2, Single(0), Single(0), Single(100), Single(100), Single(0), Single(0), Single(100), Single(100)));
            records = new List<byte[]> { PlusComment(Enumerable.Repeat(image.Concat(draw), 9).SelectMany(part => part).ToArray()) };
        } else if (content == "picture under a deep clip") {
            // A picture of 20,000 shapes drawn 50,000 times where it nests too deep to be written.
            byte[] inner = BuildEmf(100, 100, Enumerable.Range(0, 20_000).Select(index => EmfRecord(43, index % 50, 10, 90, 90)).ToList());
            var plus = new List<byte>(BlueRectangle(0, 0, 100, 100));
            for (int index = 0; index < 63; index++) {
                // SetClipPath with a different triangle each time, combined with the clip before.
                plus.AddRange(PlusRecord(0x4008, 0x0301, Ints(unchecked((int)0xDBC01002), 3, 0x4000, 0, 100, index | 100 << 16, 0x00810100)));
                plus.AddRange(PlusRecord(0x4033, 0x0101));
            }
            plus.AddRange(PlusRecord(0x4008, 0x0500, Ints(unchecked((int)0xDBC01002), 2, 3, inner.Length).Concat(inner).ToArray()));
            byte[] draw = PlusRecord(0x401A, 0, Ints(0, 2, Single(0), Single(0), Single(100), Single(100), Single(0), Single(0), Single(100), Single(100)));
            for (int index = 0; index < 50_000; index++) plus.AddRange(draw);
            records = new List<byte[]> { PlusComment(plus.ToArray()) };
        } else if (content == "open inversions") {
            // Shapes that each lie over every inversion before them.
            byte[] white = EmfRecord(37, unchecked((int)0x80000000)), black = EmfRecord(37, unchecked((int)0x80000004));
            for (int index = 0; index < 10_000; index++) records.AddRange(new[] { white, PatternInvert(index % 50, index / 50, 50, 100), black, EmfRecord(43, 0, 0, 100, 100) });
        } else if (content == "line ends") {
            // An arrow of 20,000 points at both ends of 3,000 lines.
            const int Points = 20_000;
            byte[] shape = Ints(unchecked((int)0xDBC01002), Points, 0x4000).Concat(Enumerable.Range(0, Points).SelectMany(index => Ints((index * 7 & 0xFF) | (index * 13 & 0xFF) << 16)))
                .Concat(Enumerable.Range(0, Points).Select(index => (byte)(index == 0 ? 0 : index == Points - 1 ? 0x81 : 1))).ToArray();
            byte[] cap = Ints(unchecked((int)0xDBC01002), 0, 1, 0, 0, 0, 0, 0, Single(10), Single(1), 0, 0, 0, 0, shape.Length).Concat(shape).ToArray();
            var plus = new List<byte>(PlusRecord(0x4008, 0x0200, Pen(0x1800, Ints(cap.Length).Concat(cap).Concat(Ints(cap.Length)).Concat(cap).ToArray())));
            byte[] line = PlusRecord(0x400D, 0, 2, Single(10), Single(50), Single(90), Single(50));
            for (int index = 0; index < 3_000; index++) plus.AddRange(line);
            records = new List<byte[]> { PlusComment(plus.ToArray()) };
        } else {
            for (int index = 0; index < 8; index++) records.Add(OversizedBitmapRecord());
            records.Add(Mask(7000, 1, 0x008800C6));                            // SRCAND
            records.Add(Mask(1, 7000, 0x00EE0086));                            // SRCPAINT
        }

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out _, out string? omitted, CancellationToken.None));

        Assert.Contains(omission, omitted);

        static byte[] Mask(int width, int height, int operation) {
            byte[] record = StretchDibRecord(10, 10, 50, 50, new byte[(width * 3 + 3) / 4 * 4 * height]);
            WriteInt32LittleEndian(record, 40, width);
            WriteInt32LittleEndian(record, 44, height);
            WriteInt32LittleEndian(record, 68, operation);
            WriteInt32LittleEndian(record, 84, width);
            WriteInt32LittleEndian(record, 88, height);
            return record;
        }
    }

    [Fact]
    public void MetafileThatOnlySavesStatesIsNotDrawn() {
        var records = Enumerable.Repeat(EmfRecord(33), 250_000).ToList();      // SAVEDC
        records.Add(EmfRecord(43, 10, 10, 90, 90));

        Assert.False(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out _));
        // States that are restored again cost nothing in the end.
        records = Enumerable.Repeat(new[] { EmfRecord(33), EmfRecord(34, -1) }, 250_000).SelectMany(pair => pair).ToList();
        records.Add(EmfRecord(43, 10, 10, 90, 90));
        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out _, out bool complete));
        Assert.True(complete);
    }

    [Fact]
    public void EmfPlusStatesAreRestoredByTheirIndexAndLeaveRoomForLaterOnes() {
        byte[] Save(int index) => PlusRecord(0x4025, 0, Ints(index));
        byte[] Restore(int index) => PlusRecord(0x4026, 0, Ints(index));
        byte[] pairs = Enumerable.Range(0, 200_000).SelectMany(index => Save(index).Concat(Restore(index))).ToArray();
        // An unknown state is ignored without a search through the saved ones.
        byte[] unknown = Enumerable.Range(0, 100_000).SelectMany(index => Save(index + 2)).Concat(Enumerable.Repeat(Restore(1), 500_000).SelectMany(record => record)).ToArray();
        // The transform between the last two applies only until the state is restored.
        byte[] plus = pairs.Concat(unknown).Concat(Save(1)).Concat(PlusRecord(0x402D, 0, Ints(Single(50), Single(0)))).Concat(Restore(1)).Concat(BlueRectangle(0, 0, 50, 100)).ToArray();

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.OmittedContent);
        Assert.Equal(OfficeColor.Blue, image!.GetPixel(image.Width / 4, 10));
        Assert.NotEqual(OfficeColor.Blue, image.GetPixel(image.Width * 3 / 4, 10));
    }

    [Fact]
    public void SelectedWmfClipRegionReplacesTheOneBefore() {
        static byte[] Region(short left, short right) => WmfRecord(0x06FF, 0, 6, 0, 0, 0, 1, 2, left, 0, right, 200, 2, 0, 200, left, right, 2);
        byte[] wmf = BuildPlaceableWmf(0, 0, 400, 200, 100, new List<byte[]> {
            WmfRecord(0x02FC, 0, 0x00FF, 0, 0), WmfRecord(0x012D, 0),          // a red brush, selected
            Region(0, 100), Region(300, 400),                                  // CREATEREGION
            WmfRecord(0x012C, 1), WmfRecord(0x012C, 2),                        // SELECTCLIPREGION
            WmfRecord(0x041B, 200, 400, 0, 0)                                  // RECTANGLE
        });

        Assert.True(OfficeRasterImageDecoder.TryDecode(wmf, null, out OfficeRasterImage? image, out _));

        Assert.Equal(OfficeColor.Red, image!.GetPixel(image.Width * 7 / 8, image.Height / 2));
        Assert.NotEqual(OfficeColor.Red, image.GetPixel(image.Width / 8, image.Height / 2));
    }

    [Fact]
    public void MetafileTextInAWideRectangleIsDrawnCompletely() {
        string text = string.Join(" ", Enumerable.Repeat("word", 200_000));
        byte[] font = Ints(unchecked((int)0xDBC01002), Single(10), 2, 0, 0, 5).Concat(Encoding.Unicode.GetBytes("Arial\0")).ToArray();
        byte[] value = Ints(unchecked((int)0xFF000000), 9, text.Length, Single(0), Single(0), Single(1e9F), Single(50)).Concat(Encoding.Unicode.GetBytes(text)).ToArray();
        byte[] plus = PlusRecord(0x4008, 0x0600, font).Concat(PlusRecord(0x401C, 0x8000, value)).ToArray();

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), out byte[] svg, out bool complete));

        Assert.True(complete);
        Assert.Equal(text, XDocument.Load(new MemoryStream(svg)).Descendants().Single(element => element.Name.LocalName == "text").Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void InvertedBitmapsAroundAMaskAreOnePictureOnlyWhenTheyAreTheSame(bool same) {
        // SRCINVERT, SRCAND with a black and a white pixel, SRCINVERT again.
        byte[] red = { 0, 0, 255, 0, 0, 255, 0, 0 }, blue = { 255, 0, 0, 255, 0, 0, 0, 0 }, mask = { 0, 0, 0, 255, 255, 255, 0, 0 };
        var records = new List<byte[]> { Bitmap(red, 0x00660046), Bitmap(mask, 0x008800C6), Bitmap(same ? red : blue, 0x00660046), EmfRecord(43, 0, 0, 5, 5) };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg, out string? omitted, CancellationToken.None));

        Assert.Equal(same ? null : "SRCINVERT bitmap", omitted);
        Assert.Equal(same, XDocument.Load(new MemoryStream(svg)).Descendants(SvgNamespace + "image").Count() == 1);

        static byte[] Bitmap(byte[] pixels, int operation) {
            byte[] record = StretchDibRecord(10, 10, 80, 80, pixels);
            WriteInt32LittleEndian(record, 68, operation);
            return record;
        }
    }

    [Fact]
    public void LinesOfTransparentTextAreAsTransparentAsTheText() {
        // DrawString in half transparent red with an underlined and struck out font.
        byte[] font = Ints(unchecked((int)0xDBC01002), Single(20), 2, 12, 0, 5).Concat(Encoding.Unicode.GetBytes("Arial\0")).ToArray();
        byte[] value = Ints(unchecked((int)0x80FF0000), 9, 4, Single(0), Single(0), Single(100), Single(50)).Concat(Encoding.Unicode.GetBytes("Text")).ToArray();
        byte[] plus = PlusRecord(0x4008, 0x0600, font).Concat(PlusRecord(0x401C, 0x8000, value)).ToArray();

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), out byte[] svg));

        List<string?> opacities = XDocument.Load(new MemoryStream(svg)).Root!.Elements().Select(element => (string?)element.Attribute("fill-opacity")).ToList();
        Assert.Equal(3, opacities.Count);
        Assert.Equal("0.502", Assert.Single(opacities.Distinct()));
    }

    [Fact]
    public void MetafilesNestedThroughBitmapObjectsShareOneDepthLimit() {
        byte[] picture = BuildEmf(100, 100, new List<byte[]> { EmfRecord(43, 10, 10, 90, 90) });
        for (int level = 0; level < 200; level++) {
            // An EMF+ bitmap object whose compressed data is the metafile of the level below, drawn beside a rectangle.
            byte[] image = PlusRecord(0x4008, 0x0500, Ints(unchecked((int)0xDBC01002), 1, 0, 0, 0, 0, 1).Concat(picture).ToArray());
            byte[] draw = PlusRecord(0x401A, 0, Ints(0, 2, Single(0), Single(0), Single(100), Single(100), Single(0), Single(0), Single(100), Single(100)));
            picture = BuildEmf(100, 100, new List<byte[]> { PlusComment(image.Concat(draw).Concat(BlueRectangle(0, 0, 10, 10)).ToArray()) });
        }

        Assert.True(OfficeMetafileSvgConverter.TryConvert(picture, out byte[] svg, out string? omitted, CancellationToken.None));

        Assert.Contains("picture inside the picture", omitted);
        Assert.InRange(XDocument.Load(new MemoryStream(svg)).Descendants(SvgNamespace + "path").Count(), 2, 10);
    }

    [Fact]
    public void ClearOfAnEmfPlusPictureRemovesWhatWasDrawnBefore() {
        byte[] plus = BlueRectangle(0, 0, 50, 100).Concat(PlusRecord(0x4009, 0, 0)).Concat(BlueRectangle(50, 0, 50, 100)).ToArray();

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), null, out OfficeRasterImage? image, out _));

        Assert.Equal(0, image!.GetPixel(image.Width / 4, 10).A);
        Assert.Equal(OfficeColor.Blue, image.GetPixel(image.Width * 3 / 4, 10));
    }

    [Fact]
    public void ShapesOutsideAnInvertedAreaKeepTheirColour() {
        // PATBLT with PATINVERT and the white stock brush over the left half, twice, with black rectangles between the two.
        byte[] invert = EmfRecord(76, 0, 0, 0, 0, 0, 0, 50, 100, 0x005A0049, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0);
        var records = new List<byte[]> {
            EmfRecord(37, unchecked((int)0x80000000)), invert, EmfRecord(37, unchecked((int)0x80000004)),
            EmfRecord(43, 10, 10, 30, 90), EmfRecord(43, 60, 10, 90, 90), EmfRecord(37, unchecked((int)0x80000000)), invert
        };

        Assert.True(OfficeMetafileSvgConverter.TryConvert(BuildEmf(100, 100, records), out byte[] svg, out bool complete));

        Assert.True(complete);
        Assert.Equal(new[] { "#FFFFFF", "#000000" }, XDocument.Load(new MemoryStream(svg)).Descendants(SvgNamespace + "path").Select(path => (string?)path.Attribute("fill")?.Value.ToUpperInvariant()).Where(fill => fill != "NONE"));
    }

    [Fact]
    public void GradientDrawnByInvertingThePageFillsTheShapeBetweenTheTwoPasses() {
        // Red, green and blue strips in XOR mode, a black ellipse with a black outline, the same strips again.
        var strips = new List<byte[]>();
        int[] colors = { 0x0000FF, 0x00FF00, 0xFF0000 };
        for (int index = 0; index < 3; index++) {
            strips.Add(EmfRecord(39, index + 1, 0, colors[index], 0));
            strips.Add(EmfRecord(37, index + 1));
            strips.Add(EmfRecord(43, index * 30, 0, index * 30 + 30, 100));
        }
        byte[] noPen = EmfRecord(37, unchecked((int)0x80000008)), xor = EmfRecord(20, 7), copy = EmfRecord(20, 13);
        var records = new List<byte[]> { noPen, xor };
        records.AddRange(strips);
        records.AddRange(new[] { copy, EmfRecord(37, unchecked((int)0x80000004)), EmfRecord(37, unchecked((int)0x80000007)), EmfRecord(42, 5, 10, 85, 90), noPen, xor });
        records.AddRange(strips);

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, records), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Red, At(image!, 20, 50));
        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), At(image!, 45, 50));
        Assert.Equal(OfficeColor.Blue, At(image!, 75, 50));
        Assert.Equal(0, At(image!, 2, 5).A);
        Assert.Equal(0, At(image!, 45, 4).A);
    }

    [Theory]
    [InlineData(0, 128)]
    [InlineData(0x80, 188)]                                                    // Mixed as light.
    public void PathGradientRunsFromTheColoursOfItsCornersToItsCentre(int gammaFlag, int middle) {
        // A white centre at 50, 50; the corners are black, black, blue and blue.
        int black = unchecked((int)0xFF000000), blue = unchecked((int)0xFF0000FF);
        byte[] brush = Ints(unchecked((int)0xDBC01002), 3, gammaFlag, 4, -1, Single(50), Single(50), 4, black, black, blue, blue, 4,
            Single(0), Single(0), Single(100), Single(0), Single(100), Single(100), Single(0), Single(100));
        byte[] plus = PlusRecord(0x4008, 0x0100, brush).Concat(PlusRecord(0x400A, 0, 0, 1, Single(0), Single(0), Single(100), Single(100))).ToArray();

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        AssertNear(255, 255, 255, At(image!, 50, 50));
        AssertNear(middle, middle, middle, At(image!, 50, 25));
        AssertNear(middle, middle, 255, At(image!, 50, 75));
        Assert.InRange(At(image!, 1, 50).B, 110, 200);                         // Halfway between the black and the blue corner.
    }

    [Fact]
    public void LineEndsOfAnEmfPlusPenAreDrawnBesideTheLine() {
        // A blue pen 10 wide with a round anchor at the start and an arrow at the end.
        byte[] plus = PlusRecord(0x4008, 0x0200, Pen(0x6, Ints(0x12, 0x14))).Concat(PlusRecord(0x400D, 0, 2, Single(30), Single(50), Single(80), Single(50))).ToArray();

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, new List<byte[]> { PlusComment(plus) }), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Blue, At(image!, 50, 50));
        Assert.Equal(0, At(image!, 50, 58).A);                                 // The line itself reaches 5 to each side,
        Assert.Equal(OfficeColor.Blue, At(image!, 30, 58));                    // the anchor and the arrow 10.
        Assert.Equal(OfficeColor.Blue, At(image!, 65, 57));
        Assert.Equal(0, At(image!, 77, 55).A);
    }

    [Fact]
    public void DeviceBitmapTakesItsColoursFromTheTextOrTheSelectedPalette() {
        byte[] wmf = BuildPlaceableWmf(0, 0, 100, 100, 100, new List<byte[]> {
            WmfRecord(0x0209, 0x00FF, 0),                                      // SETTEXTCOLOR red
            WmfRecord(0x0201, 0, 0x00FF),                                      // SETBKCOLOR blue
            WmfRecord(0x0B23, 0x0020, 0x00CC, 1, 2, 0, 0, 50, 100, 0, 0, 0, 2, 1, 2, 0x0101, 0x0040),
            WmfRecord(0x00F7, 0x0300, 2, 0xFF00, 0, 0xFFFF, 0),                // CREATEPALETTE green, yellow
            WmfRecord(0x0234, 0),                                              // SELECTPALETTE
            WmfRecord(0x0B23, 0x0020, 0x00CC, 1, 2, 0, 0, 50, 100, 50, 0, 0, 2, 1, 2, 0x0801, 0x0100)
        });

        Assert.True(OfficeRasterImageDecoder.TryDecode(wmf, null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Red, At(image!, 20, 25));
        Assert.Equal(OfficeColor.Blue, At(image!, 80, 25));
        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), At(image!, 20, 75));
        Assert.Equal(OfficeColor.FromRgb(255, 255, 0), At(image!, 80, 75));
    }

    [Fact]
    public void LineAcrossAnInvertedAreaKeepsItsColourBesideIt() {
        byte[] white = EmfRecord(37, unchecked((int)0x80000000)), invert = PatternInvert(30, 0, 40, 100);
        var records = new List<byte[]> {
            white, invert, EmfRecord(38, 1, 0, 8, 0, 0x000000), EmfRecord(37, 1), EmfRecord(27, 0, 50), EmfRecord(54, 100, 50), invert
        };

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, records), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Black, At(image!, 15, 50));
        Assert.Equal(OfficeColor.White, At(image!, 50, 50));
        Assert.Equal(OfficeColor.Black, At(image!, 85, 50));
    }

    [Fact]
    public void FillAfterAnOutlineInAnInvertedAreaKeepsItsColour() {
        byte[] white = EmfRecord(37, unchecked((int)0x80000000)), black = EmfRecord(37, unchecked((int)0x80000004)), noPen = EmfRecord(37, unchecked((int)0x80000008));
        var records = new List<byte[]> {
            white, PatternInvert(0, 0, 50, 100), EmfRecord(37, unchecked((int)0x80000005)), EmfRecord(43, 10, 10, 40, 90),
            noPen, black, EmfRecord(43, 60, 10, 90, 40),                       // Beside the open inversion,
            white, PatternInvert(0, 0, 50, 100), black, EmfRecord(43, 60, 60, 90, 90) // and after it is taken back.
        };

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, records), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        Assert.Equal(OfficeColor.Black, At(image!, 75, 25));
        Assert.Equal(OfficeColor.Black, At(image!, 75, 75));
    }

    [Theory]
    [InlineData(9, 0x000000, 0xFFFFFF)]                                        // AND: white lines on black
    [InlineData(15, 0xFFFFFF, 0x000000)]                                       // OR: black lines on white
    public void PatternCombinedWithThePageLeavesItWhereThePatternIsNeutral(int mode, int background, int line) {
        // A cross hatch over a red rectangle.
        var records = new List<byte[]> {
            EmfRecord(37, unchecked((int)0x80000008)), EmfRecord(39, 1, 0, 0x0000FF, 0), EmfRecord(37, 1), EmfRecord(43, 0, 0, 100, 100),
            EmfRecord(25, background), EmfRecord(39, 2, 2, line, 4), EmfRecord(37, 2), EmfRecord(20, mode), EmfRecord(43, 0, 0, 100, 100)
        };

        Assert.True(OfficeRasterImageDecoder.TryDecode(BuildEmf(100, 100, records), null, out OfficeRasterImage? image, out OfficeRasterDecodeInfo info));

        Assert.Null(info.Diagnostic);
        List<OfficeColor> row = Enumerable.Range(20, 200).Select(x => image!.GetPixel(x, image.Height / 2 + 5)).ToList();
        Assert.Contains(OfficeColor.Red, row);
        Assert.Contains(mode == 9 ? OfficeColor.Black : OfficeColor.White, row);
    }

    // The pixel at a place given in hundredths of the picture.
    private static OfficeColor At(OfficeRasterImage image, int x, int y) => image.GetPixel(image.Width * x / 100, image.Height * y / 100);

    private static void AssertNear(int red, int green, int blue, OfficeColor color) {
        Assert.InRange(color.R, red - 8, red + 8);
        Assert.InRange(color.G, green - 8, green + 8);
        Assert.InRange(color.B, blue - 8, blue + 8);
    }

    // PATBLT with PATINVERT and the selected brush.
    private static byte[] PatternInvert(int x, int y, int width, int height) =>
        EmfRecord(76, 0, 0, 0, 0, x, y, width, height, 0x005A0049, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0);

    // A solid blue EMF+ pen, 10 pixels wide, with the optional data its flags name.
    private static byte[] Pen(int flags, byte[] data) =>
        Ints(unchecked((int)0xDBC01002), 0, flags, 2, Single(10)).Concat(data).Concat(Ints(unchecked((int)0xDBC01002), 0, unchecked((int)0xFF0000FF))).ToArray();

    private static byte[] BlueRectangle(float x, float y, float width, float height) =>
        PlusRecord(0x400A, 0x8000, Ints(unchecked((int)0xFF0000FF), 1, Single(x), Single(y), Single(width), Single(height)));

    private static int Single(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);

    private static byte[] Ints(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();

    private static byte[] PlusRecord(int type, int flags, params int[] values) => PlusRecord(type, flags, Ints(values));

    private static byte[] PlusRecord(int type, int flags, byte[] data) {
        var record = new byte[12 + (data.Length + 3) / 4 * 4];
        WriteUInt16LittleEndian(record, 0, (ushort)type);
        WriteUInt16LittleEndian(record, 2, (ushort)flags);
        WriteInt32LittleEndian(record, 4, record.Length);
        WriteInt32LittleEndian(record, 8, record.Length - 12);
        Buffer.BlockCopy(data, 0, record, 12, data.Length);
        return record;
    }

    // EMR_COMMENT that holds the EMF+ header and the given EMF+ records.
    private static byte[] PlusComment(byte[] records) {
        byte[] plus = PlusRecord(0x4001, 1, unchecked((int)0xDBC01002), 1, 96, 96).Concat(records).ToArray();
        var comment = new byte[16 + plus.Length];
        WriteInt32LittleEndian(comment, 0, 70);
        WriteInt32LittleEndian(comment, 4, comment.Length);
        WriteInt32LittleEndian(comment, 8, plus.Length + 4);
        WriteInt32LittleEndian(comment, 12, 0x2B464D45);                       // "EMF+"
        Buffer.BlockCopy(plus, 0, comment, 16, plus.Length);
        return comment;
    }

    private sealed class BlueMetafileCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(4, 4, OfficeColor.Blue);
            return contentType == "image/x-emf";
        }
    }
}
