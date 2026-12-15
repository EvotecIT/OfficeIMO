using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing.Tests;

/// <summary>Format and attribute choices the printer service makes for an IPP printer, from its Get-Printer-Attributes answer.</summary>
public sealed class IppPrinterDeliveryTests {
    private static readonly IppPrinterCapabilities PdfAndRaster = new() {
        DocumentFormats = ["application/octet-stream", "application/pdf", "image/pwg-raster"],
        Media = ["na_letter_8.5x11in", "iso_a4_210x297mm", "custom_min_3x5in", "custom_max_8.5x14in"],
        MediaDefault = "na_letter_8.5x11in",
        MediaSizes = [new IppMedia(21590, 27940) { SizeName = "na_letter_8.5x11in" }, new IppMedia(21000, 29700) { SizeName = "iso_a4_210x297mm" }],
        MediaSources = ["auto", "main", "by-pass-tray"],
        Sides = ["one-sided", "two-sided-long-edge", "two-sided-short-edge"],
        ColorModes = ["auto", "color", "monochrome"],
        MaxCopies = 99,
        Orientations = [IppOrientation.Portrait, IppOrientation.Landscape],
        PrintScaling = ["auto", "fit", "none"],
        PwgRasterResolutions = [new(150, 150, IppResolutionUnits.DotsPerInch), new(300, 300, IppResolutionUnits.DotsPerInch), new(600, 600, IppResolutionUnits.DotsPerInch)],
        PwgRasterTypes = ["black_1", "sgray_8", "srgb_8"],
        Resolutions = [new(118, 118, IppResolutionUnits.DotsPerCentimeter)]
    };

    [Fact]
    public void CapabilitiesMapMediaSourcesAndFeaturesAndSkipCustomRanges() {
        PrinterCapabilities capabilities = IppPdfPrinter.MapCapabilities("ipp://printer/ipp/print", PdfAndRaster);

        Assert.Equal(["na_letter_8.5x11in", "iso_a4_210x297mm"], capabilities.Media.Select(media => media.Id));
        Assert.Equal(612, capabilities.DefaultMedia!.Size!.Value.Width.ToPoints(), 1);
        Assert.Equal(["main", "by-pass-tray"], capabilities.PaperSources.Select(source => source.Id));
        Assert.True(capabilities.SupportsDuplex);
        Assert.True(capabilities.SupportsColor);
        Assert.Equal(99, capabilities.MaximumCopies);
        Assert.Equal(new PrinterDpi(300, 300), Assert.Single(capabilities.Resolutions));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public void ColorVectorJobsSendPdfWithMediaAndNoScaling(int copies) {
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 2), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Copies = copies, Duplex = PrintDuplex.LongEdge }, PdfAndRaster);

        Assert.Equal(IppDocumentKind.VectorPdf, plan.Kind);
        Assert.Equal("application/pdf", plan.DocumentFormat);
        Assert.Equal(copies, plan.JobOptions.Copies);
        Assert.Equal("two-sided-long-edge", plan.JobOptions.Sides);
        Assert.Equal("iso_a4_210x297mm", plan.JobOptions.Media);
        Assert.Null(plan.JobOptions.Orientation); // the composed PDF pages carry their own orientation
        Assert.Equal("none", plan.JobOptions.PrintScaling);
        Assert.Equal("color", plan.JobOptions.ColorMode);
        Assert.Equal(0, plan.Ignored.Count);
    }

    [Theory]
    [InlineData(PrintContentKind.Vector, PrintColorMode.Grayscale, true, 99)]
    [InlineData(PrintContentKind.Raster, PrintColorMode.Color, false, 99)]
    // A monochrome PDF printer that cannot make the copies itself keeps the raster path and its document copies.
    [InlineData(PrintContentKind.Vector, PrintColorMode.Grayscale, false, 1)]
    public void RasterizedGrayscaleAndRasterJobsUsePwgRaster(PrintContentKind kind, PrintColorMode color, bool rasterizeGrayscale, int maxCopies) {
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 3, color), kind,
            new PrintDeliveryOptions { PrinterName = "p", Copies = 2, MaximumRasterDpi = 400, RasterizeGrayscale = rasterizeGrayscale },
            new IppPrinterCapabilities {
                DocumentFormats = PdfAndRaster.DocumentFormats, Media = PdfAndRaster.Media, MediaSizes = PdfAndRaster.MediaSizes, ColorModes = PdfAndRaster.ColorModes,
                MaxCopies = maxCopies, PwgRasterResolutions = PdfAndRaster.PwgRasterResolutions, PwgRasterTypes = PdfAndRaster.PwgRasterTypes
            });

        Assert.Equal(IppDocumentKind.PwgRaster, plan.Kind);
        Assert.Equal("image/pwg-raster", plan.DocumentFormat);
        Assert.Equal(300, plan.RasterDpi);
        Assert.Equal(color == PrintColorMode.Grayscale ? RasterColorSpace.Gray8 : RasterColorSpace.Rgb8, plan.ColorSpace);
        Assert.Equal(color == PrintColorMode.Grayscale ? "monochrome" : "color", plan.JobOptions.ColorMode);
        // Multi-sheet raster copies are repeated in the document so they stay collated.
        Assert.Equal(1, plan.JobOptions.Copies);
        Assert.Equal(2, plan.SoftwareCopies);
        Assert.Null(plan.JobOptions.Orientation);
        Assert.Equal(["iso_a4_210x297mm", "iso_a4_210x297mm", "iso_a4_210x297mm"], plan.MediaNames);
    }

    [Fact]
    public void PrintersWithoutPwgRasterReceiveRasterPdfAndThoseWithNeitherFormatAreRefused() {
        var pdfOnly = new IppPrinterCapabilities { DocumentFormats = ["application/pdf"], MaxCopies = 1 };
        Assert.Equal(IppDocumentKind.RasterPdf, Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1, PrintColorMode.Grayscale),
            PrintContentKind.Vector, new PrintDeliveryOptions { PrinterName = "p" }, pdfOnly).Kind);
        // Without media keywords or media-col support, the paper size cannot be requested, and neither can more copies than the printer makes.
        IppDeliveryPlan limited = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Copies = 2 }, pdfOnly);
        Assert.Equal([new PrintSetting(PrintSettingKind.Copies, "2", "1", true), new PrintSetting(PrintSettingKind.Paper, "210 x 297 mm", null, true)], limited.Ignored.ToList());
        Assert.Equal(1, limited.JobOptions.Copies);
        var urfOnly = new IppPrinterCapabilities { DocumentFormats = ["image/urf"] };
        PrinterException refused = Assert.Throws<PrinterException>(() => Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p" }, urfOnly));
        Assert.Equal(PrinterFailureReason.UnsupportedDocument, refused.Reason);
    }

    [Fact]
    public void RasterFormatsArePreferredPwgThenAppleRasterThenPclmThenRasterPdf() {
        PrintPlan gray = Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1, PrintColorMode.Grayscale);
        var options = new PrintDeliveryOptions { PrinterName = "p", RasterizeGrayscale = true, Duplex = PrintDuplex.LongEdge };
        var urf = new IppPrinterCapabilities {
            DocumentFormats = ["image/urf", "application/PCLm", "application/pdf"], UrfSupported = ["CP1", "W8", "SRGB24", "RS300-600", "DM3"],
            PclmResolutions = [new(600, 600, IppResolutionUnits.DotsPerInch)], PclmStripHeight = 32, Sides = ["one-sided", "two-sided-long-edge"]
        };
        IppDeliveryPlan apple = Plan(gray, PrintContentKind.Vector, options, urf);
        Assert.Equal((IppDocumentKind.UrfRaster, "image/urf", 300, "rotated"), (apple.Kind, apple.DocumentFormat, apple.RasterDpi, apple.SheetBack));

        var pclm = new IppPrinterCapabilities {
            DocumentFormats = ["application/PCLm", "application/pdf"], PclmResolutions = [new(600, 600, IppResolutionUnits.DotsPerInch)],
            PclmStripHeight = 32, PclmBackSide = "flipped", Sides = ["one-sided", "two-sided-long-edge"]
        };
        IppDeliveryPlan strips = Plan(gray, PrintContentKind.Vector, options, pclm);
        Assert.Equal((IppDocumentKind.Pclm, "application/PCLm", 32, "flipped"), (strips.Kind, strips.DocumentFormat, strips.StripHeight, strips.SheetBack));

        // Apple raster without a usable color space or resolution counts as not accepted.
        var unusable = new IppPrinterCapabilities { DocumentFormats = ["image/urf", "application/pdf"], UrfSupported = ["CP1", "RS300"] };
        Assert.Equal(IppDocumentKind.RasterPdf, Plan(gray, PrintContentKind.Vector, options, unusable).Kind);
    }

    [Fact]
    public void SizesOutsideTheListAreCheckedAgainstCustomAndRollRanges() {
        var roll = new IppPrinterCapabilities {
            DocumentFormats = ["application/pdf"], Media = ["iso_a4_210x297mm", "roll_min_2x3in", "roll_max_8.5x1000in"],
            MediaSizes = [new IppMedia(21000, 29700) { SizeName = "iso_a4_210x297mm" }],
            MediaRanges = [new IppMediaRange(5080, 21590, 7620, 2540000, IsRoll: true)]
        };
        PrinterCapabilities capabilities = IppPdfPrinter.MapCapabilities("ipp://printer/ipp/print", roll);
        PrinterCustomMediaRange range = Assert.Single(capabilities.CustomMediaRanges);
        Assert.True(range.IsRoll);

        var options = new PrintDeliveryOptions { PrinterName = "p" };
        // A 4 x 40 inch banner fits the roll; a 10 inch wide sheet does not.
        Assert.Equal(0, Plan(Sheets(OfficeLength.Points(288), OfficeLength.Points(2880), 1), PrintContentKind.Vector, options, roll).Ignored.Count);
        IppDeliveryPlan wide = Plan(Sheets(OfficeLength.Points(720), OfficeLength.Points(720), 1), PrintContentKind.Vector, options, roll);
        Assert.Equal(PrintSettingKind.Paper, Assert.Single(wide.Ignored.ToList()).Kind);
        Assert.Null(wide.JobOptions.MediaCol);

        // A fixed 8.5 inch roll cuts a 4 inch sheet only with 8.5 inches across the feed, so that orientation is requested.
        var fixedWidth = new IppPrinterCapabilities {
            DocumentFormats = ["application/pdf"], Media = ["iso_a4_210x297mm"], MediaSizes = roll.MediaSizes,
            MediaRanges = [new IppMediaRange(21590, 21590, 7620, 2540000, IsRoll: true)]
        };
        IppDeliveryPlan cut = Plan(Sheets(OfficeLength.Points(612), OfficeLength.Points(288), 1), PrintContentKind.Vector, options, fixedWidth);
        Assert.Equal(new IppMedia(21590, 10160), cut.JobOptions.MediaCol);

        // Rendered as raster, the same cut is sent landscape so the pixels match the requested media.
        var rasterRoll = new IppPrinterCapabilities {
            DocumentFormats = ["image/pwg-raster"], Media = fixedWidth.Media, MediaSizes = fixedWidth.MediaSizes, MediaRanges = fixedWidth.MediaRanges,
            PwgRasterResolutions = PdfAndRaster.PwgRasterResolutions, PwgRasterTypes = PdfAndRaster.PwgRasterTypes
        };
        Assert.True(Plan(Sheets(OfficeLength.Points(612), OfficeLength.Points(288), 1), PrintContentKind.Raster, options, rasterRoll).LandscapeFeed);
        Assert.False(Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Raster, options, rasterRoll).LandscapeFeed);
    }

    [Fact]
    public void ColorAndOversizedJobsFallBackToRasterPdfInsteadOfAGrayOrTooDenseFormat() {
        var grayUrf = new IppPrinterCapabilities { DocumentFormats = ["image/urf", "application/pdf"], UrfSupported = ["W8", "RS300"], MaxCopies = 99 };
        var options = new PrintDeliveryOptions { PrinterName = "p" };
        Assert.Equal(IppDocumentKind.RasterPdf, Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Raster, options, grayUrf).Kind);
        Assert.Equal(IppDocumentKind.UrfRaster,
            Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1, PrintColorMode.Grayscale), PrintContentKind.Raster, options, grayUrf).Kind);

        // 600 dpi A3 needs about 70 million pixels, past the 36 million budget; A4 fits.
        var dense = new IppPrinterCapabilities { DocumentFormats = ["image/urf", "application/pdf"], UrfSupported = ["W8", "RS600"], MaxCopies = 99 };
        var a3 = new OfficePageSize(OfficeLength.Points(842), OfficeLength.Points(1191));
        Assert.Equal(IppDocumentKind.RasterPdf, Plan(Sheets(a3.Width, a3.Height, 1, PrintColorMode.Grayscale), PrintContentKind.Raster, options, dense).Kind);
        Assert.Equal(IppDocumentKind.UrfRaster,
            Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1, PrintColorMode.Grayscale), PrintContentKind.Raster, options, dense).Kind);

        // A 1200 dpi printer renders at 300 dpi with each pixel repeated four times, or 60 dpi under a 72 dpi limit.
        var fine = new IppPrinterCapabilities { DocumentFormats = ["image/urf", "application/pdf"], UrfSupported = ["W8", "RS1200"], MaxCopies = 99 };
        PrintPlan card = Sheets(OfficeLength.Points(144), OfficeLength.Points(216), 1, PrintColorMode.Grayscale);
        IppDeliveryPlan scaled = Plan(card, PrintContentKind.Raster, options, fine);
        Assert.Equal((IppDocumentKind.UrfRaster, 1200, 4), (scaled.Kind, scaled.RasterDpi, scaled.RasterScale));
        Assert.Equal(IppDocumentKind.UrfRaster, Plan(card, PrintContentKind.Raster, new PrintDeliveryOptions { PrinterName = "p", MaximumRasterDpi = 72 }, fine).Kind);
        // A 600 dpi printer that also takes PDF can expand rows from a 60 dpi render.
        var laser = new IppPrinterCapabilities { DocumentFormats = ["image/urf", "application/pdf"], UrfSupported = ["W8", "RS600"], MaxCopies = 99 };
        Assert.Equal(IppDocumentKind.UrfRaster, Plan(card, PrintContentKind.Raster, new PrintDeliveryOptions { PrinterName = "p", MaximumRasterDpi = 72 }, laser).Kind);
    }

    [Fact]
    public void FinishingsAreLeftOutWhenCopiesAreRepeatedInTheDocument() {
        var stapler = new IppPrinterCapabilities {
            DocumentFormats = PdfAndRaster.DocumentFormats, Media = PdfAndRaster.Media, MediaSizes = PdfAndRaster.MediaSizes, MaxCopies = 99,
            PwgRasterResolutions = PdfAndRaster.PwgRasterResolutions, PwgRasterTypes = PdfAndRaster.PwgRasterTypes, Finishings = [(int)PrintFinishing.Staple]
        };
        var options = new PrintDeliveryOptions { PrinterName = "p", Finishings = { PrintFinishing.Staple } };
        Assert.Equal([(int)PrintFinishing.Staple], Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 3), PrintContentKind.Raster, options, stapler).JobOptions.Finishings);

        // Two copies of a three-sheet raster job travel as one six-sheet set, which the printer would staple together.
        options.Copies = 2;
        IppDeliveryPlan repeated = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 3), PrintContentKind.Raster, options, stapler);
        Assert.Null(repeated.JobOptions.Finishings);
        Assert.Equal(new PrintSetting(PrintSettingKind.Finishing, "Staple", null, true), Assert.Single(repeated.Ignored.ToList()));
    }

    [Fact]
    public void UnsupportedSidesAreReportedAndPaperSourcesUseMediaCol() {
        var simplex = new IppPrinterCapabilities {
            DocumentFormats = ["application/pdf"], Sides = ["one-sided"], MediaSources = ["main"], Media = ["iso_a4_210x297mm"]
        };
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Height, OfficePageSizes.A4.Width, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Duplex = PrintDuplex.ShortEdge, PaperSourceId = "main" }, simplex);

        Assert.Equal(new PrintSetting(PrintSettingKind.Duplex, "ShortEdge", null, true), Assert.Single(plan.Ignored.ToList()));
        Assert.Null(plan.JobOptions.Sides);
        Assert.Null(plan.JobOptions.Media);
        Assert.Equal(new IppMedia(21000, 29700) { SizeName = "iso_a4_210x297mm", Source = "main" }, plan.JobOptions.MediaCol);
        plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", PaperSourceId = "by-pass-tray" }, simplex);
        Assert.Equal(new PrintSetting(PrintSettingKind.PaperSource, "by-pass-tray", null, true), Assert.Single(plan.Ignored.ToList()));
        Assert.Equal("iso_a4_210x297mm", plan.JobOptions.Media);
    }

    [Fact]
    public void ThePrintersAnswerReplacesTheCopiesExpectedFromItsCapabilities() {
        var five = new IppPrinterCapabilities { DocumentFormats = ["application/pdf"], Media = ["iso_a4_210x297mm"], MaxCopies = 5 };
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Copies = 10 }, five);
        Assert.Equal(new PrintSetting(PrintSettingKind.Copies, "10", "5", true), Assert.Single(plan.Ignored.ToList()));

        plan.Ignored.AddAttributes(["copies"]);
        Assert.Equal(new PrintSetting(PrintSettingKind.Copies, "10", null, true) { Attribute = "copies" }, Assert.Single(plan.Ignored.ToList()));
    }

    [Fact]
    public void LongJobNamesKeepTheLongestWholePrefixThatFitsTheIppLimit() {
        string Name(string name) => Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", DocumentName = name }, PdfAndRaster).JobOptions.JobName!;

        Assert.Equal(new string('a', 255), Name(new string('a', 100_000)));
        Assert.Equal(new string('ł', 127), Name(new string('ł', 200)));
        Assert.Equal("aa" + string.Concat(Enumerable.Repeat("🖨", 63)), Name("aa" + string.Concat(Enumerable.Repeat("🖨", 70))));
    }

    [Fact]
    public void GrayscaleIsListedAmongTheCheckedSettings() {
        PrintJob job = PrintJob.Create(PdfDocument.Create(d => d.Page(page => page.Size(OfficePageSizes.A4))), new PrintLayoutOptions { ColorMode = PrintColorMode.Grayscale });
        PrintPreflight check = PrintPreflight.Create(job, new PrintDeliveryOptions { PrinterName = "p" }, "p", PrintValidation.IppValidateJob, PrintDuplex.PrinterDefault, []);
        Assert.Equal(new PrintSetting(PrintSettingKind.Color, "Grayscale", "Grayscale"), Assert.Single(check.Settings, setting => setting.Kind == PrintSettingKind.Color));
    }

    [Fact]
    public void UnlistedSizesAreRequestedByDimensionsAndMixedSizesLeaveMediaToEachPage() {
        var custom = new OfficePageSize(OfficeLength.Points(250), OfficeLength.Points(400));
        IppDeliveryPlan plan = Plan(Sheets(custom.Width, custom.Height, 1), PrintContentKind.Vector, new PrintDeliveryOptions { PrinterName = "p" }, PdfAndRaster);
        Assert.Equal(new IppMedia(8819, 14111), plan.JobOptions.MediaCol);

        var mixed = new PrintPlan(2, [1, 2], [new PrintSheet(1, OfficePageSizes.A4, []), new PrintSheet(2, OfficePageSizes.Letter, [])]);
        plan = Plan(mixed, PrintContentKind.Vector, new PrintDeliveryOptions { PrinterName = "p" }, PdfAndRaster);
        Assert.Null(plan.JobOptions.Media);
        Assert.Null(plan.JobOptions.MediaCol);
        Assert.Equal(["iso_a4_210x297mm", "na_letter_8.5x11in"], plan.MediaNames);
    }

    [Fact]
    public void SoftwareCopiesFollowThePrinterDefaultSidesWhenTheJobOmitsThem() {
        var duplexDefault = new IppPrinterCapabilities {
            DocumentFormats = PdfAndRaster.DocumentFormats, Media = PdfAndRaster.Media, MediaSizes = PdfAndRaster.MediaSizes, MaxCopies = 99,
            Sides = PdfAndRaster.Sides, SidesDefault = "two-sided-short-edge",
            PwgRasterResolutions = PdfAndRaster.PwgRasterResolutions, PwgRasterTypes = PdfAndRaster.PwgRasterTypes
        };
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 3, PrintColorMode.Grayscale), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Copies = 2 }, duplexDefault);

        Assert.Null(plan.JobOptions.Sides);
        Assert.Equal(2, plan.SoftwareCopies);
        Assert.True(plan.Duplex);
        Assert.True(plan.Tumble);
        // The second copy starts on a fresh sheet rather than the back of the first copy's last sheet.
        Assert.Equal(new int?[] { 0, 1, 2, null, 0, 1, 2 }, RasterJobStream.PageSequence(3, plan.SoftwareCopies, plan.Duplex));

        plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 3, PrintColorMode.Grayscale), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", Copies = 2, Duplex = PrintDuplex.SingleSided }, duplexDefault);
        Assert.Equal("one-sided", plan.JobOptions.Sides);
        Assert.False(plan.Duplex);
    }

    [Fact]
    public void DuplexCopiesStartOnANewSheetAndBackSidesFollowTheSheetBackRule() {
        Assert.Equal(new int?[] { 0, 1, 2, null, 0, 1, 2 }, RasterJobStream.PageSequence(3, 2, duplex: true));
        Assert.Equal(new int?[] { 0, 1, 0, 1 }, RasterJobStream.PageSequence(2, 2, duplex: true));
        Assert.Equal((false, true), RasterJobStream.BackSideTransform("flipped", tumble: false));
        Assert.Equal((true, false), RasterJobStream.BackSideTransform("flipped", tumble: true));
        Assert.Equal((true, true), RasterJobStream.BackSideTransform("rotated", tumble: false));
        Assert.Equal((false, false), RasterJobStream.BackSideTransform("normal", tumble: true));
    }

    [Fact]
    public void SoftwareCopiesReuseEachEncodedSheetAndMatchRenderingItAgain() {
        PdfDocument document = PdfDocument.Create(c => {
            foreach (string label in new[] { "One", "Two", "Three" })
                c.Page(p => p.Size(OfficeLength.Points(144), OfficeLength.Points(216)).Content(content => content.Paragraph(label)));
        });
        PrintJob job = PrintJob.Create(document, new() { ColorMode = PrintColorMode.Grayscale });
        var plan = new IppDeliveryPlan(new PrintDeliveryOptions(), job.Plan) {
            Kind = IppDocumentKind.PwgRaster, SoftwareCopies = 2, Duplex = true, SheetBack = "rotated", RasterDpi = 72, ColorSpace = RasterColorSpace.Gray8
        };
        using var reused = new RasterJobStream(job, plan, default);
        using var rendered = new RasterJobStream(job, plan, keptPageBytes: 0, default);
        Assert.Equal(ReadAll(rendered), ReadAll(reused));
        Assert.Equal(3, reused.ReusedPages); // 3 sheets x 2 copies render 3 times, not 6.
        Assert.Equal(0, rendered.ReusedPages);

        byte[] pixels = Enumerable.Range(0, 4096).Select(index => (byte)(index % 7 == 0 ? 0 : 255)).ToArray();
        Assert.Equal(pixels, PackedSheetPixels.Pack(pixels, 32, 32, 300).Unpack());
    }

    private static byte[] ReadAll(Stream stream) {
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    [Fact]
    public void LandscapeSheetsTurnToThePortraitFeedWithTheirTopOnTheLeftEdge() {
        // A 3x2 landscape raster: red top-left, blue top-right, the rest white.
        var raster = new OfficeRasterImage(3, 2);
        for (int y = 0; y < 2; y++) for (int x = 0; x < 3; x++) raster.SetPixel(x, y, OfficeColor.White);
        raster.SetPixel(0, 0, OfficeColor.Red);
        raster.SetPixel(2, 0, OfficeColor.Blue);

        byte[] rgb = RasterJobStream.DevicePixels(raster, 3, false, false, out int width, out int height, default);

        Assert.Equal((2, 3), (width, height));
        Assert.Equal(new byte[] { 0, 0, 255 }, rgb.Take(3)); // top-left now holds the top-right corner
        Assert.Equal(new byte[] { 255, 0, 0 }, rgb.Skip((2 * width + 0) * 3).Take(3)); // bottom-left holds the top-left corner
        byte[] mirrored = RasterJobStream.DevicePixels(raster, 1, true, true, out _, out _, default);
        Assert.Equal((byte)((0 * 77 + 0 * 150 + 255 * 29 + 128) >> 8), mirrored[(2 * width + 1)]); // rotated 180 degrees

        var page = new RasterPage(width, height, 600, 600, RasterColorSpace.Rgb8, rgb, 10, 600);
        var row = new byte[page.Width * 3];
        page.AddRowFromTemplate(9, row, 0);
        Assert.Equal(Enumerable.Repeat(new byte[] { 0, 0, 255 }, 10).SelectMany(pixel => pixel), row.Take(30));
        page.AddRowFromTemplate(29, row, 0);
        Assert.Equal(new byte[] { 255, 0, 0 }, row.Take(3));
        Assert.Throws<InvalidOperationException>(() => new RasterPage(width, height, 600, 600, RasterColorSpace.Rgb8, rgb, 10, 599));

        // Media fed long edge first keeps landscape sheets as they are and turns portrait ones.
        RasterJobStream.DevicePixels(raster, 3, false, false, out width, out height, default, landscapeFeed: true);
        Assert.Equal((3, 2), (width, height));
        var portrait = new OfficeRasterImage(2, 3);
        RasterJobStream.DevicePixels(portrait, 3, false, false, out width, out height, default, landscapeFeed: true);
        Assert.Equal((3, 2), (width, height));
    }

    [Fact]
    public void ScaledRowsMatchDevicePixelsAcrossStripBoundaries() {
        var scaled = new RasterPage(2, 2, 600, 600, RasterColorSpace.Gray8, [1, 2, 3, 4], 10);
        byte[] expected = Enumerable.Range(0, 400).Select(i => (byte)(1 + i / 200 * 2 + i % 20 / 10)).ToArray();
        var device = new RasterPage(20, 20, 600, 600, RasterColorSpace.Gray8, expected);
        foreach (RasterDocumentWriter writer in new RasterDocumentWriter[] {
            new PwgRasterWriter(Stream.Null, 1), new UrfRasterWriter(Stream.Null, 1), new PclmRasterWriter(Stream.Null, 7)
        }) Assert.Equal(writer.EncodePage(device), writer.EncodePage(scaled));
    }

    [Theory]
    [InlineData(300, 600, 2)]  // The default limit on a 600 dpi-only laser renders at 300 dpi.
    [InlineData(250, 600, 3)]  // The largest whole fraction within the limit.
    [InlineData(600, 600, 1)]  // A caller asking for 600 dpi gets true 600 dpi.
    [InlineData(72, 600, 10)]  // Expand a 60 dpi source row tenfold.
    public void PrintersListingOnlyHigherResolutionsRenderAtAFractionWithinTheLimit(double maximumDpi, int printerDpi, int expectedScale) {
        IppPrinterCapabilities printer = new() {
            DocumentFormats = ["image/pwg-raster"], Media = PdfAndRaster.Media, MediaSizes = PdfAndRaster.MediaSizes, MaxCopies = 99,
            Sides = PdfAndRaster.Sides, PwgRasterTypes = PdfAndRaster.PwgRasterTypes,
            PwgRasterResolutions = [new(printerDpi, printerDpi, IppResolutionUnits.DotsPerInch)]
        };
        IppDeliveryPlan plan = Plan(Sheets(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height, 1), PrintContentKind.Vector,
            new PrintDeliveryOptions { PrinterName = "p", MaximumRasterDpi = maximumDpi }, printer);

        Assert.Equal(printerDpi, plan.RasterDpi);
        Assert.Equal(expectedScale, plan.RasterScale);
    }

    [Fact]
    public void OversizeDeviceSideUsesPdfEvenWhenPixelCountFits() {
        var printer = new IppPrinterCapabilities {
            DocumentFormats = ["image/pwg-raster", "application/pdf"], PwgRasterTypes = PdfAndRaster.PwgRasterTypes,
            PwgRasterResolutions = [new(600, 600, IppResolutionUnits.DotsPerInch)]
        };
        var sheets = Sheets(OfficeLength.Points(60), OfficeLength.Points(8000), 1, PrintColorMode.Grayscale);
        var plan = Plan(sheets, PrintContentKind.Vector, new PrintDeliveryOptions { PrinterName = "p", MaximumRasterDpi = 72 }, printer);
        Assert.Equal(IppDocumentKind.RasterPdf, plan.Kind);
    }

    [Fact]
    public void ExpandedRasterAccountsForBothRoundedDimensionsBeforeSubmission() {
        var printer = new IppPrinterCapabilities {
            DocumentFormats = ["image/pwg-raster"], PwgRasterTypes = PdfAndRaster.PwgRasterTypes,
            PwgRasterResolutions = [new(600, 600, IppResolutionUnits.DotsPerInch)]
        };
        var sheets = Sheets(OfficeLength.Points(601), OfficeLength.Points(862), 1);
        var plan = Plan(sheets, PrintContentKind.Vector, new PrintDeliveryOptions { PrinterName = "p", MaximumRasterDpi = 150 }, printer);
        Assert.Equal(5, plan.RasterScale);
    }

    private static IppDeliveryPlan Plan(PrintPlan sheets, PrintContentKind kind, PrintDeliveryOptions options, IppPrinterCapabilities printer) =>
        IppPdfPrinter.Plan(sheets, kind, 36_000_000, options, printer, "p");

    private static PrintPlan Sheets(OfficeLength width, OfficeLength height, int count, PrintColorMode color = PrintColorMode.Color) =>
        new(count, Enumerable.Range(1, count).ToArray(),
            Enumerable.Range(1, count).Select(number => new PrintSheet(number, new OfficePageSize(width, height), [])).ToArray(), color);
}
