using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Ocr;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Image;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderOcrPreparedImageTests {
    private static readonly OfficeImageSourceCrop Crop = new(0.2D, 0.25D, 0.3D, 0.25D);

    [Theory]
    [InlineData("docx")]
    [InlineData("pptx")]
    [InlineData("xlsx")]
    [InlineData("rtf")]
    public async Task OnlyTheVisiblePartOfACroppedPictureIsRecognized(string format) {
        // The red value of a pixel tells its column and the green value its row.
        var picture = new OfficeRasterImage(10, 4);
        for (int y = 0; y < 4; y++) {
            for (int x = 0; x < 10; x++) picture.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 20), (byte)(y * 50), 0));
        }
        byte[] png = picture.ToBytes(OfficeImageExportFormat.Png);
        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(CreateFile(format, png), "document." + format);
        var sizes = new List<(int?, int?)>();
        var corners = new List<(int, int, int, int)>();
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage sent = OfficeRasterImageDecoder.Decode(request.Payload);
            sizes.Add((request.PixelWidth, request.PixelHeight));
            corners.Add((sent.Width, sent.Height, sent.GetPixel(0, 0).R / 20, sent.GetPixel(0, 0).G / 50));
            return Task.FromResult(new OcrResult { Text = "Seen", Spans = new[] {
                new OcrTextSpan { Text = "Seen", Level = OcrTextSpanLevel.Word, Region = new OcrRegion { X = 1, Y = 0, Width = 2, Height = 1 } }
            } });
        });

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(engine);

        Assert.Equal(new[] { (5, 2, 2, 1), (10, 4, 0, 0) }, corners.OrderBy(static corner => corner.Item1));
        Assert.Equal(new (int?, int?)[] { (5, 2), (10, 4) }, sizes.OrderBy(static size => size.Item1));
        // Places count in the pixels of the picture in the file.
        Assert.Equal(new[] { (1D, 0D), (3D, 1D) }, result.Recognitions.Select(static item => item.Result.Spans[0].Region!)
            .Select(static region => (region.X, region.Y)).OrderBy(static place => place));
        // The asset stays the picture that the file holds.
        Assert.All(result.Document.Assets, asset => Assert.Equal(png, asset.PayloadBytes));
    }

    [Fact]
    public async Task ACroppedPictureThatCannotBeCutIsNotRecognizedAsAWhole() {
        var document = new OfficeDocumentReadResult {
            Assets = new[] { new OfficeDocumentAsset { Id = "a", Kind = "image", MediaType = "image/png", PayloadBytes = new byte[] { 1, 2, 3 }, Crop = Crop } },
            OcrCandidates = new[] { new OfficeDocumentOcrCandidate { Id = "a-ocr", Kind = "image", AssetId = "a" } }
        };

        OfficeDocumentOcrExecutionResult result = await document.ApplyOcrAsync(
            new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Hidden" })));

        Assert.Equal(0, result.Report.RecognizedCandidateCount);
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-visible-part-unavailable");
    }

    [Theory]
    [InlineData(@"\picw10\pich4")]
    // A size of zero or less says nothing.
    [InlineData(@"\picw10\pich4\picwgoal0")]
    [InlineData(@"\picw10\pich4\picwgoal-150")]
    [InlineData("")]
    public async Task AnRtfPictureWhoseCropHasNoSizeToRelateToIsNotRecognizedAsAWhole(string size) {
        string png = string.Concat(new OfficeRasterImage(10, 4).ToBytes(OfficeImageExportFormat.Png).Select(static value => value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture)));
        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
            Encoding.ASCII.GetBytes(@"{\rtf1\ansi Text {\pict\pngblip" + size + @"\piccropl30 " + png + @"}\par}"), "document.rtf");

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(
            new DelegateOcrEngine("fixture", (request, _) => Task.FromResult(new OcrResult { Text = "Width " + request.PixelWidth })));

        // 30 twips are 2 of the 10 pixels.
        if (size.Length > 0) Assert.Equal("Width 8", Assert.Single(result.Recognitions).Result.Text);
        else Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-visible-part-unavailable");
        Assert.Equal(size.Length > 0 ? 1 : 0, result.Report.RecognizedCandidateCount);
    }

    /// <summary>A camera stores the pixels as its sensor saw them, with the direction beside them.</summary>
    [Theory]
    [InlineData(1, 0, 0)]
    [InlineData(2, 24, 0)]
    [InlineData(3, 24, 8)]
    [InlineData(4, 0, 8)]
    [InlineData(5, 0, 0)]
    [InlineData(6, 8, 0)]
    [InlineData(7, 8, 24)]
    [InlineData(8, 0, 24)]
    public async Task APhotoIsRecognizedUprightAndPlacedInItsOwnPixels(int orientation, int left, int top) {
        var photo = new OfficeRasterImage(32, 16, OfficeColor.White);
        photo.FillRectangle(0, 0, 8, 8, OfficeColor.Black);
        var metadata = new OfficeImageMetadata();
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)orientation);
        byte[] jpeg = photo.ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Metadata = metadata });
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder().AddImageHandler(new ReaderImageOptions { IncludeAssetPayloads = true })
            .Build().ReadDocument(jpeg, "photo.jpg");
        (int, int) sentAt = default;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage sent = OfficeRasterImageDecoder.Decode(request.Payload, new OfficeRasterDecodeOptions { ApplyExifOrientation = false });
            var dark = Enumerable.Range(0, sent.Width * sent.Height).Select(index => (X: index % sent.Width, Y: index / sent.Width))
                .Where(pixel => sent.GetPixel(pixel.X, pixel.Y).R < 128).ToArray();
            sentAt = (dark.Min(static pixel => pixel.X), dark.Min(static pixel => pixel.Y));
            return Task.FromResult(new OcrResult { Text = "Block", Spans = new[] { new OcrTextSpan {
                Text = "Block", Level = OcrTextSpanLevel.Word, Region = new OcrRegion { X = sentAt.Item1, Y = sentAt.Item2, Width = 8, Height = 8 }
            } } });
        });

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(engine);

        Assert.Equal((left, top), sentAt);
        OcrRegion region = Assert.Single(Assert.Single(result.Recognitions).Result.Spans).Region!;
        Assert.Equal((0D, 0D, 8D, 8D), (region.X, region.Y, region.Width, region.Height));
    }

    /// <summary>Creates a file that shows a picture twice, once cropped.</summary>
    private static byte[] CreateFile(string format, byte[] png) {
        switch (format) {
            case "docx":
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Cropped").AddImage(png).Crop = Crop;
                    document.AddParagraph("Whole").AddImage(png);
                    return document.ToBytes();
                }
            case "pptx":
                using (PowerPointDocument document = PowerPointDocument.Create()) {
                    PowerPointSlide slide = document.AddSlide();
                    slide.AddImage(png).Crop = Crop;
                    slide.AddImage(png);
                    return document.ToBytes();
                }
            case "xlsx":
                using (ExcelDocument document = ExcelDocument.Create()) {
                    ExcelSheet sheet = document.AddSheet("Images");
                    sheet.AddImage(1, 1, png).Crop = Crop;
                    sheet.AddImage(9, 1, png);
                    return document.ToBytes();
                }
            default:
                string data = string.Concat(png.Select(static value => value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))) + "}";
                return Encoding.ASCII.GetBytes(@"{\rtf1\ansi {\pict\pngblip\picw10\pich4\picwgoal150\pichgoal60\piccropl30\piccropt15\piccropr45\piccropb15 " + data +
                    @"\par {\pict\pngblip\picw10\pich4\picwgoal150\pichgoal60 " + data + @"\par}");
        }
    }
}
