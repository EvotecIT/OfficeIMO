using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Ocr;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Image;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderOcrPreparedImageTests {
    private static readonly OfficeImageSourceCrop Crop = new(0.2D, 0.25D, 0.3D, 0.25D);

    /// <summary>The same crop of a picture of 10 x 4 pixels as OpenDocument states it, in lengths of the picture at 96 DPI.</summary>
    private static readonly OfficeInsets OdfCrop = new(OfficeLength.Points(1.5D), OfficeLength.Points(0.75D), OfficeLength.Points(2.25D), OfficeLength.Points(0.75D));

    [Theory]
    [InlineData("docx")]
    [InlineData("docx-vml")]
    [InlineData("odt")]
    [InlineData("odp")]
    [InlineData("pptx")]
    [InlineData("xlsx")]
    [InlineData("rtf")]
    // Strict files state the edges as percentages.
    [InlineData("docx-percent")]
    [InlineData("pptx-percent")]
    [InlineData("xlsx-percent")]
    public async Task OnlyTheVisiblePartOfACroppedPictureIsRecognized(string format) {
        // The red value of a pixel tells its column and the green value its row.
        var picture = new OfficeRasterImage(10, 4);
        for (int y = 0; y < 4; y++) {
            for (int x = 0; x < 10; x++) picture.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 20), (byte)(y * 50), 0));
        }
        byte[] png = picture.ToBytes(OfficeImageExportFormat.Png);
        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(CreateFile(format, png), "document." + format.Split('-')[0]);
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

        // JSON leaves out the picture. With its bytes back, still only the visible part is recognized.
        OfficeDocumentReadResult transported = OfficeDocumentReadResult.Parse(source.ToJson());
        foreach (OfficeDocumentAsset asset in transported.Assets) asset.PayloadBytes = png;
        corners.Clear();
        await transported.ApplyOcrAsync(engine);
        Assert.Equal(new[] { (5, 2, 2, 1), (10, 4, 0, 0) }, corners.OrderBy(static corner => corner.Item1));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void JsonKeepsWhetherAPhotoIsTurnedAsTheCameraRecorded(bool turned) {
        var source = new OfficeDocumentReadResult { Assets = new[] { new OfficeDocumentAsset { Id = "a", Kind = "image", UsesRecordedOrientation = turned } } };

        Assert.Equal(turned, Assert.Single(OfficeDocumentReadResult.Parse(source.ToJson()).Assets).UsesRecordedOrientation);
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

    /// <summary>A few rows of a large picture can hold a line of text. An edge of less than a pixel hides nothing.</summary>
    [Theory]
    [InlineData(0.0004D, 9996)]
    [InlineData(0.00001D, 10000)]
    public async Task EveryHiddenRowOfALargePictureIsLeftOut(double top, int expectedHeight) {
        byte[] png = new OfficeRasterImage(4, 10000, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png);
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddImage(png).Crop = new OfficeImageSourceCrop(0D, top, 0D, 0D);
        OcrRequest? sent = null;

        await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(document.ToBytes(), "document.docx").ApplyOcrAsync(new DelegateOcrEngine("fixture", (request, _) => {
            sent = request;
            return Task.FromResult(new OcrResult { Text = "Seen" });
        }));

        Assert.Equal(expectedHeight, sent!.PixelHeight);
        Assert.Equal(expectedHeight == 10000, sent.Payload.ToArray().SequenceEqual(png));
    }

    /// <summary>One edge can hide the whole picture. No last column of it is sent to an engine.</summary>
    [Theory]
    [InlineData("docx", "<a:srcRect [^>]*/>", "<a:srcRect l=\"100000\"/>")]
    [InlineData("pptx", "<a:srcRect [^>]*/>", "<a:srcRect b=\"100000\"/>")]
    [InlineData("xlsx", " r=\"[0-9]+\"", " r=\"120%\"")]
    [InlineData("docx-vml", "cropleft=[^/]*", "cropleft=\"65536f\"")]
    [InlineData("odt", "rect\\([^)]*\\)", "rect(0pt, 0pt, 0pt, 7.5pt)")]
    [InlineData("rtf", "piccropl30[^ ]*", "piccropl150")]
    public async Task APictureThatIsCroppedAwayIsNotRecognized(string format, string crop, string everything) {
        byte[] file = CreateFile(format, new OfficeRasterImage(10, 4).ToBytes(OfficeImageExportFormat.Png));
        bool changed = false;
        string Change(string text) {
            changed |= Regex.IsMatch(text, crop);
            return Regex.Replace(text, crop, everything);
        }
        if (format == "rtf") file = Encoding.ASCII.GetBytes(Change(Encoding.ASCII.GetString(file)));
        else file = Replace(file, format.Split('-')[0] switch { "docx" => "word/document.xml", "pptx" => "ppt/slides/slide1.xml", "xlsx" => "xl/drawings/drawing1.xml", _ => "content.xml" }, Change);
        Assert.True(changed);

        OfficeDocumentOcrExecutionResult result = await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(file, "document." + format.Split('-')[0])
            .ApplyOcrAsync(new DelegateOcrEngine("fixture", static (request, _) => Task.FromResult(new OcrResult { Text = "Width " + request.PixelWidth })));

        Assert.Equal(new[] { "Width 10" }, result.Recognitions.Where(static item => item.Result.Text.Length > 0).Select(static item => item.Result.Text));
        Assert.Contains(result.Diagnostics, static item => item.Code == "ocr-visible-part-unavailable");
    }

    /// <summary>Two VML shapes show the outer parts of one image, whose middle neither of them shows. A repeated shape adds nothing.</summary>
    [Fact]
    public async Task EachVmlPlacementOfAnImageKeepsItsCrop() {
        var picture = new OfficeRasterImage(10, 4);
        for (int x = 0; x < 10; x++) picture.SetPixel(x, 0, OfficeColor.FromRgb((byte)(x * 20), 0, 0));
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddImage(picture.ToBytes(OfficeImageExportFormat.Png));
        byte[] file = Replace(document.ToBytes(), "word/document.xml", static xml => {
            string id = Regex.Match(xml, "r:embed=\"([^\"]+)\"").Groups[1].Value;
            string Shape(string crop) => "<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:imagedata r:id=\"" + id + "\" " + crop + "/></v:shape></w:pict></w:r></w:p>";
            return Regex.Replace(xml, "<w:p[ >].*</w:p>", Shape("cropright=\".7\"") + Shape("cropleft=\".7\"") + Shape("cropright=\".7\""), RegexOptions.Singleline);
        });
        var parts = new List<(int, int)>();

        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(file, "document.docx");
        await source.ApplyOcrAsync(new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage sent = OfficeRasterImageDecoder.Decode(request.Payload);
            parts.Add((sent.Width, sent.GetPixel(0, 0).R / 20));
            return Task.FromResult(new OcrResult { Text = "Seen" });
        }));

        Assert.Equal(new[] { (3, 0), (3, 7) }, parts);
        Assert.Equal(new int?[] { 0, 1 }, source.Assets.Select(static asset => asset.Location.SourceBlockIndex));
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
    [InlineData(3, 24, 8, OfficeImageExportFormat.Png)]
    [InlineData(6, 8, 0, OfficeImageExportFormat.Png)]
    public async Task APhotoIsRecognizedUprightAndPlacedInItsOwnPixels(int orientation, int left, int top, OfficeImageExportFormat format = OfficeImageExportFormat.Jpeg) {
        var photo = new OfficeRasterImage(32, 16, OfficeColor.White);
        photo.FillRectangle(0, 0, 8, 8, OfficeColor.Black);
        var metadata = new OfficeImageMetadata();
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)orientation);
        byte[] file = photo.ToBytes(format, new OfficeRasterEncodingOptions { Metadata = metadata });
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder().AddImageHandler(new ReaderImageOptions { IncludeAssetPayloads = true })
            .Build().ReadDocument(file, "photo" + format.GetFileExtension());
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

    /// <summary>Points follow from the resolution, which a turned picture has the other way round. With a place on a page they are
    /// those of the page already.</summary>
    [Theory]
    [InlineData(1, true, false)]
    [InlineData(3, false, false)]
    [InlineData(6, false, false)]
    [InlineData(8, false, false)]
    [InlineData(6, false, true)]
    public async Task WordsInPointsStayInPlaceInAChangedPicture(int orientation, bool cropped, bool onPage) {
        var picture = new OfficeRasterImage(40, 16, OfficeColor.White);
        picture.FillRectangle(16, 4, 8, 4, OfficeColor.Black);
        var metadata = new OfficeImageMetadata { Resolution = new OfficeImageResolution(200D, 100D) };
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)orientation);
        byte[] file = picture.ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Metadata = metadata });
        var source = new OfficeDocumentReadResult {
            Assets = new[] { new OfficeDocumentAsset { Id = "a", Kind = "image", MediaType = "image/png", PayloadBytes = file, Width = 40, Height = 16,
                UsesRecordedOrientation = true, Crop = cropped ? Crop : default } },
            OcrCandidates = new[] { new OfficeDocumentOcrCandidate { Id = "a-ocr", Kind = "image", AssetId = "a",
                Region = onPage ? new OfficeDocumentRegion { X = 100D, Y = 50D, Width = 16D, Height = 40D } : null } }
        };
        OcrRegion? reported = null;
        var engine = new DelegateOcrEngine("fixture", (request, _) => {
            OfficeRasterImage sent = OfficeRasterImage.Load(request.Payload, new OfficeRasterDecodeOptions { ApplyExifOrientation = false });
            var dark = Enumerable.Range(0, sent.Width * sent.Height).Select(index => (X: index % sent.Width, Y: index / sent.Width))
                .Where(pixel => sent.GetPixel(pixel.X, pixel.Y).R < 128).ToArray();
            double left = dark.Min(static pixel => pixel.X), top = dark.Min(static pixel => pixel.Y);
            double x = 72D / sent.Metadata!.Resolution!.PhysicalDpiX!.Value, y = 72D / sent.Metadata.Resolution.PhysicalDpiY!.Value;
            reported = new OcrRegion { X = left * x, Y = top * y, Width = (dark.Max(static pixel => pixel.X) + 1 - left) * x, Height = (dark.Max(static pixel => pixel.Y) + 1 - top) * y };
            return Task.FromResult(new OcrResult { Text = "Block", Spans = new[] { new OcrTextSpan {
                Text = "Block", Level = OcrTextSpanLevel.Word, CoordinateUnit = OcrCoordinateUnit.Points, Region = reported
            } } });
        });

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(engine);

        OcrRegion region = Assert.Single(Assert.Single(result.Recognitions).Result.Spans).Region!;
        OcrRegion expected = onPage ? reported! : new OcrRegion { X = 16D * 72D / 200D, Y = 4D * 72D / 100D, Width = 8D * 72D / 200D, Height = 4D * 72D / 100D };
        Assert.Equal(expected.X, region.X, 1);
        Assert.Equal(expected.Y, region.Y, 1);
        Assert.Equal(expected.Width, region.Width, 1);
        Assert.Equal(expected.Height, region.Height, 1);
    }

    /// <summary>A JPEG stores whole dots per inch up to 65,535, so points are read with the resolution that the picture carries.</summary>
    [Theory]
    [InlineData(299.72D, 150D)]
    [InlineData(80_000D, 0.3D)]
    public void PointsFollowTheResolutionThatAJpegCanStore(double dpiX, double dpiY) {
        byte[] file = new OfficeRasterImage(40, 16, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { Resolution = new OfficeImageResolution(dpiX, dpiY) } });
        OfficeImageResolution stored = OfficeRasterImage.Load(file).Metadata!.Resolution!;

        ReaderRecognitionImage prepared = ReaderRecognitionImage.TryPrepare(file, OfficeImageOrientation.Rotate180, OfficeImageExportFormat.Jpeg, default)!;

        OfficeImageResolution sent = OfficeRasterImage.Load(prepared.Payload).Metadata!.Resolution!;
        (double x, double y, double width, double height) = prepared.PointsToSource(0D, 0D, 40D * 72D / sent.PhysicalDpiX!.Value, 16D * 72D / sent.PhysicalDpiY!.Value);
        Assert.Equal(0D, x, 6);
        Assert.Equal(0D, y, 6);
        Assert.Equal(40D * 72D / stored.PhysicalDpiX!.Value, width, 6);
        Assert.Equal(16D * 72D / stored.PhysicalDpiY!.Value, height, 6);
    }

    /// <summary>A scan in JPEG 2000 becomes a much larger PNG when it is read. The engine gets it as JPEG when that is too large.</summary>
    [Fact]
    public async Task APictureAboveTheInputLimitIsSentAsJpeg() {
        var picture = new OfficeRasterImage(200, 200);
        var random = new Random(1);
        for (int y = 0; y < 200; y++) {
            for (int x = 0; x < 200; x++) picture.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
        }
        byte[] png = picture.ToBytes(OfficeImageExportFormat.Png);
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder().AddImageHandler(new ReaderImageOptions { IncludeAssetPayloads = true })
            .Build().ReadDocument(png, "scan.png");
        OcrRequest? sent = null;

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(new DelegateOcrEngine("fixture", (request, _) => {
            sent = request;
            return Task.FromResult(new OcrResult { Text = "Seen" });
        }), new OfficeDocumentOcrExecutionOptions { MaxInputBytesPerCandidate = png.Length - 1 });

        Assert.Equal(1, result.Report.RecognizedCandidateCount);
        Assert.Equal("image/jpeg", sent!.MediaType);
        Assert.InRange(sent.Payload.Length, 1, png.Length - 1);
    }

    /// <summary>The Reader accepts JPEG 2000 files, which few engines do.</summary>
    [Fact]
    public async Task AJpeg2000FileIsSentInAFormatThatTheEngineAccepts() {
        byte[] file = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Jpeg2000", "kakadu-lossless-gray-u8-prog1-layers1-res6.jp2"));
        int codestream = Enumerable.Range(0, file.Length - 3).First(index => file[index] == 0xFF && file[index + 1] == 0x4F && file[index + 2] == 0xFF && file[index + 3] == 0x51);
        OfficeDocumentReadResult source = new OfficeDocumentReaderBuilder().AddImageHandler(new ReaderImageOptions { IncludeAssetPayloads = true })
            .Build().ReadDocument(file.Skip(codestream).ToArray(), "scan.j2k");
        OcrRequest? sent = null;

        OfficeDocumentOcrExecutionResult result = await source.ApplyOcrAsync(new DelegateOcrEngine("fixture", (request, _) => {
            sent = request;
            return Task.FromResult(new OcrResult { Text = "Seen" });
        }, new OcrEngineCapabilities { SupportedMediaTypes = new[] { "image/png" } }));

        Assert.Equal(1, result.Report.RecognizedCandidateCount);
        Assert.Equal("image/png", sent!.MediaType);
        OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(sent.Payload);
        Assert.Equal((source.Assets[0].Width, source.Assets[0].Height), (picture.Width, picture.Height));
    }

    /// <summary>Creates a file that shows a picture twice, once cropped.</summary>
    private static byte[] CreateFile(string format, byte[] png) {
        if (format.EndsWith("-percent", StringComparison.Ordinal)) {
            string kind = format.Split('-')[0];
            return Replace(CreateFile(kind, png), kind switch { "docx" => "word/document.xml", "pptx" => "ppt/slides/slide1.xml", _ => "xl/drawings/drawing1.xml" },
                static xml => Regex.Replace(xml, "<a:srcRect [^>]*>", static match => Regex.Replace(match.Value, "\"([0-9]+)000\"", "\"$1%\"")));
        }
        switch (format) {
            case "docx":
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Cropped").AddImage(png).Crop = Crop;
                    document.AddParagraph("Whole").AddImage(png);
                    return document.ToBytes();
                }
            case "docx-vml":
                // Older versions of Word describe a picture in VML and write the crop as a part of 65536, a fraction or a percentage.
                bool cropped = true;
                return Replace(CreateFile("docx", png), "word/document.xml", xml => Regex.Replace(xml, "<w:drawing.*?embed=\"([^\"]+)\".*?</w:drawing>", match => {
                    string crop = cropped ? " cropleft=\"13108f\" croptop=\"25%\" cropright=\".3\" cropbottom=\"16384f\"" : string.Empty;
                    cropped = false;
                    return "<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:20pt;height:10pt\"><v:imagedata r:id=\"" + match.Groups[1].Value + "\"" + crop + "/></v:shape></w:pict>";
                }, RegexOptions.Singleline));
            case "odp":
                using (OdpDocument document = OdpDocument.Create()) {
                    OdpSlide slide = document.AddSlide("Pictures");
                    var bounds = new OfficeRect(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(20));
                    slide.AddImage(png, bounds).Crop = OdfCrop;
                    slide.AddImage(png, bounds);
                    return document.ToBytes();
                }
            case "odt":
                using (OdtDocument document = OdtDocument.Create()) {
                    document.AddParagraph("Cropped").AddImage(png, OfficeLength.Points(20), OfficeLength.Points(20));
                    document.AddParagraph("Whole").AddImage(png, OfficeLength.Points(20), OfficeLength.Points(20));
                    return Replace(document.ToBytes(), "content.xml", static xml => {
                        XDocument content = XDocument.Parse(xml);
                        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0", style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0", draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
                        XElement? styles = content.Root!.Element(office + "automatic-styles");
                        if (styles == null) content.Root.Element(office + "body")!.AddBeforeSelf(styles = new XElement(office + "automatic-styles"));
                        styles.Add(new XElement(style + "style", new XAttribute(style + "name", "Cut"), new XAttribute(style + "family", "graphic"),
                            new XElement(style + "graphic-properties", new XAttribute(XName.Get("clip", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"), "rect(0.75pt, 2.25pt, 0.75pt, 1.5pt)"))));
                        content.Descendants(draw + "frame").First().SetAttributeValue(draw + "style-name", "Cut");
                        return content.ToString(SaveOptions.DisableFormatting);
                    });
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

    private static byte[] Replace(byte[] package, string entryName, Func<string, string> change) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            string text;
            using (var reader = new StreamReader(archive.GetEntry(entryName)!.Open())) text = reader.ReadToEnd();
            archive.GetEntry(entryName)!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(entryName).Open());
            writer.Write(change(text));
        }
        return stream.ToArray();
    }
}
