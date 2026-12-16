using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTextShapingProviderTests {
    [Fact]
    public void ManagedPdfUsesTheSharedTypographyCorpusAndRetainsLogicalText() {
        foreach (TypographyEvidenceCase evidence in TypographyEvidenceCorpus.Cases) {
            byte[] fontData = LoadTypographyFont(evidence);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions { CompressContentStreams = false }
                .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
                .Language(evidence.Language)
                .TextShapingProvider(OfficeManagedTextShapingProvider.Instance);

            byte[] bytes = PdfDocument.Create(options)
                .Paragraph(paragraph => paragraph.AddText(evidence.Text).FontFamily(evidence.Family))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            string extracted = PdfReadDocument.Open(bytes).ExtractText();
            foreach (string logicalToken in evidence.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
                Assert.Contains(logicalToken, extracted, StringComparison.Ordinal);
            }
            // Reordered or substituted clusters need ActualText; plain right-to-left glyphs in visual
            // order map through ToUnicode, which conforming readers reorder themselves.
            if (evidence.ManagedShapingExpected && evidence.Direction != OfficeTextDirection.RightToLeft) {
                Assert.Contains("/ActualText", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
            }
            Assert.DoesNotContain(report.Warnings, warning =>
                warning.Code.Contains("font-family-substitution", StringComparison.OrdinalIgnoreCase));
        }
    }

    [Fact]
    public void VerticalDrawingRetainsLogicalTextAndReportsThePdfPositioningFallback() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D, new OfficeFontInfo(evidence.Family, 36D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180D), global::OfficeIMO.OfficeLength.Points(240D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
                }
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .Language(evidence.Language)
            .TextShapingProvider(OfficeManagedTextShapingProvider.Instance);

        byte[] bytes = PdfDocument.Create(options).Drawing(drawing).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Contains(evidence.Text, extracted, StringComparison.Ordinal);
        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
        Assert.Contains("/ActualText", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void VerticalProviderWithoutYAdvancesKeepsTheDiagnosedFallback() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(fontData, evidence.Family);
        var provider = new DirectionRecordingTextShapingProvider(
            evidence.Text, CreateGlyphMap(evidence.Text, font));
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 36D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(provider)
            .ReportDiagnosticsTo(report, "Incomplete vertical advances");

        byte[] pdf = PdfDocument.Create(options).Drawing(drawing).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(provider.Requests, request => request.Direction == OfficeTextDirection.TopToBottom);
        Assert.Contains(evidence.Text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void VerticalProviderWithPartialTextCoverageKeepsTheDiagnosedFallback() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(fontData, evidence.Family);
        OfficeShapedGlyph first = CreateGlyphMap(evidence.Text, font)[0];
        var provider = new DirectionRecordingTextShapingProvider(evidence.Text,
            new[] { new OfficeShapedGlyph(first.GlyphId, first.UnicodeText, first.TextIndex,
                advanceWidth: 0, advanceHeight: -font.UnitsPerEm, offsetX: 0, offsetY: 0) });
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 36D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(provider)
            .ReportDiagnosticsTo(report, "Partial vertical run");

        byte[] pdf = PdfDocument.Create(options).Drawing(drawing).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(evidence.Text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VerticalProviderWithBaselineRelativeOffsetsAlignsInkBeforePdfClipping(bool bold) {
        TypographyEvidenceCase evidence = Assert.Single(TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(fontData, evidence.Family);
        var glyphs = new List<OfficeShapedGlyph>();
        foreach (OfficeShapedGlyph glyph in CreateGlyphMap(evidence.Text, font)) {
            glyphs.Add(new OfficeShapedGlyph(glyph.GlyphId, glyph.UnicodeText, glyph.TextIndex,
                advanceWidth: 0, advanceHeight: -font.UnitsPerEm, offsetX: 0, offsetY: 0));
        }
        var provider = new DirectionRecordingTextShapingProvider(evidence.Text, glyphs);
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 20D, bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false, PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                }
            }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(provider)
            .ReportDiagnosticsTo(report, "Baseline-relative vertical glyphs");

        byte[] pdf = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)))
            .ToBytes();
        PixelBounds bounds = GetInkBounds(OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf)));

        Assert.Equal(evidence.Text, PdfReadDocument.Open(pdf).ExtractText());
        Assert.InRange(bounds.Y, 10, 12);
        Assert.DoesNotContain(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback");
        report.ThrowIfLoss();
    }

    [Theory]
    [InlineData((byte)0, "0")]
    [InlineData((byte)128, "0.502")]
    public void NativeVerticalTextPreservesColorAlphaAndLogicalExtraction(byte alpha, string pdfOpacity) {
        TypographyEvidenceCase evidence = Assert.Single(TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(fontData, evidence.Family);
        var glyphs = new List<OfficeShapedGlyph>();
        foreach (OfficeShapedGlyph glyph in CreateGlyphMap(evidence.Text, font)) {
            glyphs.Add(new OfficeShapedGlyph(glyph.GlyphId, glyph.UnicodeText, glyph.TextIndex,
                advanceWidth: 0, advanceHeight: -font.UnitsPerEm, offsetX: 0, offsetY: 0));
        }
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 20D), OfficeColor.FromRgba(255, 0, 0, alpha));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(new DirectionRecordingTextShapingProvider(evidence.Text, glyphs))
            .ReportDiagnosticsTo(report, "Vertical alpha");

        byte[] pdf = PdfDocument.Create(options).Drawing(drawing).ToBytes();
        string raw = Encoding.ASCII.GetString(pdf);

        Assert.Contains("/ca " + pdfOpacity + " /CA 1", raw, StringComparison.Ordinal);
        Assert.Contains("/GS1 gs", raw, StringComparison.Ordinal);
        Assert.Contains(evidence.Text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback");
        report.ThrowIfLoss();
    }

    [Fact]
    public void NativeVerticalTextFallsBackWhenCffGlyphOutlineIsMalformed() {
        const string value = "A";
        const string family = "Malformed CFF vertical";
        string fontPath = Assert.IsType<string>(PdfComplianceTestFonts.FindBundledOpenTypeCffFont());
        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfOpenTypeCffFontProgram valid = PdfOpenTypeCffFontProgram.Parse(fontData, family);
        Assert.True(valid.TryGetGlyphId('A', out int glyphId));
        OfficeOpenTypeReader reader = Assert.IsType<OfficeOpenTypeReader>(OfficeOpenTypeReader.TryCreate(fontData));
        OfficeCffFontData.CffSlice glyphBytes = OfficeCffFontData.Parse(reader, OfficeFontVariationModel.None)
            .GetCharString(glyphId);
        Assert.True(glyphBytes.Length > 0);
        fontData[glyphBytes.Offset] = 10; // callsubr with an empty stack fails only during outline decoding.
        var provider = new DirectionRecordingTextShapingProvider(value,
            new[] { new OfficeShapedGlyph(glyphId, value, 0, advanceWidth: 0,
                advanceHeight: -valid.UnitsPerEm, offsetX: 0, offsetY: 0) });
        var drawing = new OfficeDrawing(100D, 100D)
            .AddVerticalText(value, 10D, 10D, 80D, 80D, new OfficeFontInfo(family, 24D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, fontData))
            .TextShapingProvider(provider)
            .ReportDiagnosticsTo(report, "Malformed CFF glyph");

        byte[] pdf = PdfDocument.Create(options).Drawing(drawing).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(provider.Requests, request =>
            request.Direction == OfficeTextDirection.TopToBottom && request.IsOpenTypeCff);
        Assert.Contains(value, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void VerticalDrawingInsideActualTextGroupStillReportsThePdfPositioningFallback() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadTypographyFont(evidence);
        var paint = new OfficeDrawing(100D, 160D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 10D, 10D, 80D, 140D, new OfficeFontInfo(evidence.Family, 32D));
        var drawing = new OfficeDrawing(100D, 160D)
            .AddActualTextDrawing(evidence.Text, paint, 50D, 20D);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(140D), global::OfficeIMO.OfficeLength.Points(200D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
                }
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData));

        byte[] bytes = PdfDocument.Create(options).Drawing(drawing).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
        Assert.Contains(evidence.Text, PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ImportedAuthoredDirectionReachesPdfShapingAndRetainsLogicalText() {
        const string value = "abc אבג";
        const string family = "Direction Contract";
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 320 60'>"
            + "<text x='300' y='30' font-family='Direction Contract' font-size='18' fill='black' "
            + "direction='rtl' text-anchor='start'>abc אבג</text></svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(
            Encoding.UTF8.GetBytes(svg), options: null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);

        byte[] fontData = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(
            'a', 'b', 'c', ' ', 0x05D0, 0x05D1, 0x05D2);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, family);
        var glyphs = new List<OfficeShapedGlyph>();
        for (int index = 0; index < value.Length; index++) {
            Assert.True(fontProgram.TryGetGlyphId(value[index], out int glyphId));
            glyphs.Add(new OfficeShapedGlyph(glyphId, value[index].ToString(), index, fontProgram.UnitsPerEm / 2));
        }
        var provider = new DirectionRecordingTextShapingProvider(value, glyphs);
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, fontData))
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options).Drawing(drawing!).ToBytes();

        Assert.Contains(provider.Requests, request =>
            request.Direction == OfficeTextDirection.RightToLeft && !request.IsOpenTypeCff);
        Assert.Contains(value, PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        Assert.Contains("/ActualText", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void HorizontalCorpusHasComparableRenderedGeometryAcrossRasterSvgAndPdf() {
        foreach (TypographyEvidenceCase evidence in TypographyEvidenceCorpus.Cases.Where(
            item => item.Direction != OfficeTextDirection.TopToBottom)) {
            byte[] fontData = LoadTypographyFont(evidence);
            var drawing = new OfficeDrawing(560D, 100D)
                .AddFont(evidence.Family, fontData)
                .AddText(evidence.Text, 10D, 10D, 540D, 80D, new OfficeFontInfo(evidence.Family, 28D));
            var rasterOptions = new OfficeDrawingRasterRenderOptions {
                TextShapingProvider = OfficeManagedTextShapingProvider.Instance,
                TextShapingLanguage = evidence.Language
            };
            drawing.ApplyImageExportOptions(new OfficeImageExportOptions {
                TextShapingProvider = OfficeManagedTextShapingProvider.Instance,
                TextShapingLanguage = evidence.Language
            });
            PixelBounds directBounds = GetInkBounds(OfficeDrawingRasterRenderer.Render(drawing, rasterOptions));

            byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(drawing, 1D, OfficeSvgSizeUnit.Pixel);
            var svgOptions = new OfficeSvgDrawingReaderOptions();
            svgOptions.Fonts.Add(evidence.Family, fontData);
            Assert.True(OfficeSvgDrawingReader.TryRead(svg, out OfficeDrawing? svgDrawing, svgOptions), evidence.Name);
            PixelBounds svgBounds = GetInkBounds(OfficeDrawingRasterRenderer.Render(svgDrawing!, rasterOptions));

            var pdfOptions = new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(140D)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                    }
                }
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
                .Language(evidence.Language)
                .TextShapingProvider(OfficeManagedTextShapingProvider.Instance);
            byte[] pdf = PdfDocument.Create(pdfOptions)
                .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(560D), global::OfficeIMO.OfficeLength.Points(100D)))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            PixelBounds pdfBounds = GetInkBounds(OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf), rasterOptions));

            AssertGeometryClose(directBounds, svgBounds, evidence.Name + " raster/SVG", offsetX: 0, offsetY: 0);
            AssertGeometryClose(directBounds, pdfBounds, evidence.Name + " raster/PDF", offsetX: 20, offsetY: 20);
            foreach (string token in evidence.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
                Assert.Contains(token, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
            }
        }
    }

    private static PixelBounds GetInkBounds(OfficeRasterImage image) {
        int minX = image.Width, minY = image.Height, maxX = -1, maxY = -1;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor pixel = image.GetPixel(x, y);
                if (pixel.A == 0 || pixel.R >= 250 && pixel.G >= 250 && pixel.B >= 250) continue;
                minX = Math.Min(minX, x); minY = Math.Min(minY, y);
                maxX = Math.Max(maxX, x); maxY = Math.Max(maxY, y);
            }
        }
        Assert.True(maxX >= minX && maxY >= minY, "Expected rendered text ink.");
        return new PixelBounds(minX, minY, maxX - minX + 1, maxY - minY + 1);
    }

    private static void AssertGeometryClose(PixelBounds expected, PixelBounds actual, string source, int offsetX, int offsetY) {
        int positionTolerance = Math.Max(8, (int)Math.Ceiling(expected.Width * 0.25D));
        int widthTolerance = Math.Max(6, (int)Math.Ceiling(expected.Width * 0.35D));
        int heightTolerance = Math.Max(5, (int)Math.Ceiling(expected.Height * 0.35D));
        PixelBounds normalized = actual with { X = actual.X - offsetX, Y = actual.Y - offsetY };
        Assert.True(normalized.X >= expected.X - positionTolerance && normalized.X <= expected.X + positionTolerance,
            $"{source} X mismatch: expected {expected}, actual {normalized}.");
        Assert.True(normalized.Y >= expected.Y - 10 && normalized.Y <= expected.Y + 10,
            $"{source} Y mismatch: expected {expected}, actual {normalized}.");
        Assert.True(normalized.Width >= expected.Width - widthTolerance && normalized.Width <= expected.Width + widthTolerance,
            $"{source} width mismatch: expected {expected}, actual {normalized}.");
        Assert.True(normalized.Height >= expected.Height - heightTolerance && normalized.Height <= expected.Height + heightTolerance,
            $"{source} height mismatch: expected {expected}, actual {normalized}.");
    }

    private readonly record struct PixelBounds(int X, int Y, int Width, int Height);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RequiredLamAlefRetainsDiagnosedJoiningAndLogicalText(bool explicitManaged) {
        const string text = "\u0644\u0627";
        byte[] fontData = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x0644, 0x0627, 0xFEDF, 0xFE8E);
        var font = PdfTrueTypeFontProgram.Parse(fontData, "Diagnosed lam-alef");
        IOfficeTextShapingProvider? provider = explicitManaged ? OfficeManagedTextShapingProvider.Instance : null;
        int successes = 0;
        PdfGlyphRun run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Diagnosed lam-alef",
            PdfTextShapingMode.OpenTypeLigatures, provider, (_, _, _, _) => successes++));
        Assert.True(font.TryGetGlyphId(0xFEDF, out int initialLam));
        Assert.True(font.TryGetGlyphId(0xFE8E, out int finalAlef));
        Assert.Equal(new[] { finalAlef, initialLam }, run.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(text, string.Concat(run.Glyphs.OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        Assert.Null(run.SourceShapingResult);
        Assert.False(run.IsAutomaticallyShaped);
        Assert.Equal(0, successes);

        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report)
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "Diagnosed lam-alef");
        if (explicitManaged) options.UseManagedTextShaping();

        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText(text)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping"
            && warning.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(false, "\u0627\u064E")]
    [InlineData(true, "\u0627\u064E")]
    [InlineData(false, "\u05D0\u05B7")]
    [InlineData(true, "\u05D0\u05B7")]
    [InlineData(false, "\u0430\u0483")]
    [InlineData(true, "\u0430\u0483")]
    [InlineData(false, "\U0001D15F\U0001D165")]
    [InlineData(true, "\U0001D15F\U0001D165")]
    [InlineData(false, "\u0430\uA670")]
    [InlineData(true, "\u0430\uA670")]
    public void ManagedMarksRetainApproximationDiagnosticsInDefaultAndExplicitModes(bool explicitManaged, string text) {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont(0x0627, 0xFE8D, 0x064E, 0x05D0, 0x05B7, 0x0430, 0x0483, 0x1D15F, 0x1D165, 0xA670);
        if (explicitManaged) {
            var font = PdfTrueTypeFontProgram.Parse(fontData, "Managed Marks");
            int successes = 0;
            PdfGlyphRun run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Managed Marks",
                PdfTextShapingMode.OpenTypeLigatures, OfficeManagedTextShapingProvider.Instance, (_, _, _, _) => successes++));
            Assert.Equal(text, string.Concat(run.Glyphs.OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
            Assert.Equal(text, run.ActualText);
            Assert.Null(run.SourceShapingResult);
            Assert.False(run.IsAutomaticallyShaped);
            Assert.Equal(0, successes);
        }
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report)
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "Managed Marks");
        if (explicitManaged) options.UseManagedTextShaping();

        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText(text)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.True(report.HasLoss);
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-mark-positioning-or-joiner-shaping"
            && warning.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SupportedRealFontMarksRetainCompleteProviderSuccessAndLogicalPdfText(bool explicitManaged) {
        byte[] fontData = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "NotoSansArabic-Regular.ttf"));
        const string text = "\u0628\u064E";
        var font = PdfTrueTypeFontProgram.Parse(fontData, "Noto Arabic Marks");
        int successes = 0;
        IOfficeTextShapingProvider? provider = explicitManaged ? OfficeManagedTextShapingProvider.Instance : null;
        PdfGlyphRun run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Noto Arabic Marks",
            PdfTextShapingMode.OpenTypeLigatures, provider, (_, _, _, _) => successes++));

        Assert.NotNull(run.SourceShapingResult);
        Assert.Equal(text, string.Concat(run.Glyphs.OrderBy(glyph => glyph.TextIndex).Select(glyph => glyph.UnicodeText)));
        Assert.Equal(1, successes);
        Assert.Contains(run.Glyphs, glyph => glyph.AdvanceWidth1000 == 0 && glyph.OffsetY1000 != 0);

        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report)
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Noto Arabic Marks", fontData));
        if (explicitManaged) options.UseManagedTextShaping();
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText(text).FontFamily("Noto Arabic Marks")).ToBytes();

        Assert.Contains(text, PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain(report.Warnings, warning => warning.Code is "unsupported-mark-positioning-or-joiner-shaping" or "unsupported-complex-script-shaping");
        report.ThrowIfLoss();
    }

    [Fact]
    public void TextShapingProvider_ShapesEmbeddedTrueTypeComplexScriptWithoutUnsupportedWarnings() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        const string text = "\u0633\u0644\u0627\u0645";
        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Provider Font");
        if (PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram).Count > 0) {
            return;
        }

        var provider = new MappingTextShapingProvider(text, isOpenTypeCff: false, CreateGlyphMap(text, fontProgram));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Tests")
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Provider Font")
            .Language("ar-SA")
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText(text))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(provider.CallCount >= 1);
        Assert.NotNull(provider.LastRequest);
        Assert.Equal(OfficeTextDirection.RightToLeft, provider.LastRequest!.Direction);
        Assert.Equal("ar-SA", provider.LastRequest.Language);
        Assert.Equal(fontProgram.UnitsPerEm, provider.LastRequest.UnitsPerEm);
        Assert.Contains(text, extracted, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
    }

    [Fact]
    public void TextShapingProvider_DoesNotSuppressWarningsWhenProviderDeclinesRun() {
        const string text = "\u0633\u0644\u0627\u0645";
        byte[] fontData = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x0633, 0x0644, 0x0627, 0x0645);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Provider Font");
        Assert.Empty(PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram));

        var provider = new DecliningTextShapingProvider();
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Tests")
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Provider Font")
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText(text))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        Assert.True(provider.CallCount >= 1);
        // Pure RTL glyphs can retain logical extraction through ToUnicode without
        // an ActualText span. The provider contract is text preservation and loss reporting.
        Assert.Equal(text, extracted.Trim());
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void TextShapingProvider_SuppressesWarningsForAutomaticallyPlannedFallbackRun() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        const string text = "\u0633\u0644\u0627\u0645";
        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Provider Fallback");
        if (PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram).Count > 0) {
            return;
        }

        var fallbackSet = new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("OfficeIMO Provider Fallback", fontData) },
            new[] { PdfStandardFont.TimesRoman });
        var provider = new MappingTextShapingProvider(text, isOpenTypeCff: false, CreateGlyphMap(text, fontProgram));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Tests")
            .RegisterEmbeddedFontFallbacks(fallbackSet)
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText(text))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(provider.CallCount >= 1);
        Assert.Contains(text, extracted, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
    }

    [Fact]
    public void TextShapingProvider_DoesNotSuppressFallbackWarningsWhenProviderDeclinesRun() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        const string text = "\u0633\u0644\u0627\u0645";
        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Provider Fallback");
        if (PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram).Count > 0) {
            return;
        }

        var fallbackSet = new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("OfficeIMO Provider Fallback", fontData) },
            new[] { PdfStandardFont.TimesRoman });
        var provider = new DecliningTextShapingProvider();
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false
            }
            .ReportDiagnosticsTo(report, "OfficeIMO.Tests")
            .RegisterEmbeddedFontFallbacks(fallbackSet)
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText(text))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(provider.CallCount >= 1);
        Assert.Contains(text, extracted, StringComparison.Ordinal);
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
    }

    [Fact]
    public void TextShapingProvider_MapsOpenTypeCffLigatureGlyphBackToSourceText() {
        string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
        Assert.NotNull(fontPath);

        byte[] fontData = File.ReadAllBytes(fontPath!);
        PdfOpenTypeCffFontProgram fontProgram = PdfOpenTypeCffFontProgram.Parse(fontData, "OfficeIMO Source Serif CFF");
        Assert.True(fontProgram.TryGetGlyphId('o', out int oGlyphId));
        Assert.True(fontProgram.TryGetGlyphId(0xFB03, out int ffiGlyphId));
        Assert.True(fontProgram.TryGetGlyphId('c', out int cGlyphId));
        Assert.True(fontProgram.TryGetGlyphId('e', out int eGlyphId));

        var provider = new MappingTextShapingProvider(
            "office",
            isOpenTypeCff: true,
            new[] {
                new OfficeShapedGlyph(oGlyphId, "o", 0),
                new OfficeShapedGlyph(ffiGlyphId, "ffi", 1),
                new OfficeShapedGlyph(cGlyphId, "c", 4),
                new OfficeShapedGlyph(eGlyphId, "e", 5)
            });
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                CompressEmbeddedFonts = false
            }
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Source Serif CFF")
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("office"))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(provider.CallCount >= 1);
        Assert.Contains("office", extracted, StringComparison.Ordinal);
        Assert.Contains("<" + ffiGlyphId.ToString("X4", CultureInfo.InvariantCulture) + "> <006600660069>", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void TextShapingProvider_WritesDesignUnitAdvancesOffsetsAndLogicalActualText() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfTrueTypeFontProgram fontProgram = PdfTrueTypeFontProgram.Parse(fontData, "OfficeIMO Positioned Provider Font");
        Assert.True(fontProgram.TryGetGlyphId('A', out int aGlyphId));
        Assert.True(fontProgram.TryGetGlyphId('B', out int bGlyphId));
        int halfEm = fontProgram.UnitsPerEm / 2;
        int offsetX = -(fontProgram.UnitsPerEm / 10);
        int offsetY = fontProgram.UnitsPerEm / 5;
        var provider = new MappingTextShapingProvider(
            "AB",
            isOpenTypeCff: false,
            new[] {
                new OfficeShapedGlyph(aGlyphId, "A", 0, halfEm),
                new OfficeShapedGlyph(bGlyphId, "B", 1, halfEm, offsetX, offsetY)
            });
        var options = new PdfCreateOptions {
                CompressContentStreams = false
            }
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Positioned Provider Font")
            .Language("en-US")
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("AB"))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        double measured = fontProgram.MeasureTextWidth("AB", 12D, shapingProvider: provider, language: "en-US");

        Assert.Equal(12D * (halfEm + halfEm) / fontProgram.UnitsPerEm, measured, precision: 6);
        Assert.Contains("AB", extracted, StringComparison.Ordinal);
        Assert.Contains(" TJ", raw, StringComparison.Ordinal);
        Assert.Contains(" Ts", raw, StringComparison.Ordinal);
        Assert.Contains("/ActualText", raw, StringComparison.Ordinal);
        Assert.NotNull(provider.LastRequest);
        Assert.Equal(OfficeTextDirection.LeftToRight, provider.LastRequest!.Direction);
        Assert.Equal("en-US", provider.LastRequest.Language);
        Assert.Equal(fontProgram.UnitsPerEm, provider.LastRequest.UnitsPerEm);
    }

    [Fact]
    public void TextShapingProvider_PreservesSuperscriptRiseAroundPositionedGlyphs() {
        string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
        Assert.NotNull(fontPath);

        byte[] fontData = File.ReadAllBytes(fontPath!);
        PdfOpenTypeCffFontProgram fontProgram = PdfOpenTypeCffFontProgram.Parse(fontData, "OfficeIMO Positioned Superscript Font");
        Assert.True(fontProgram.TryGetGlyphId('A', out int aGlyphId));
        Assert.True(fontProgram.TryGetGlyphId('B', out int bGlyphId));
        int offsetY = fontProgram.UnitsPerEm / 5;
        var provider = new MappingTextShapingProvider(
            "AB",
            isOpenTypeCff: true,
            new[] {
                new OfficeShapedGlyph(aGlyphId, "A", 0, fontProgram.UnitsPerEm),
                new OfficeShapedGlyph(bGlyphId, "B", 1, fontProgram.UnitsPerEm, 0, offsetY)
            });
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D)
            }
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Positioned Superscript Font")
            .TextShapingProvider(provider);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(paragraph => { paragraph.AddText("AB").Superscript(); paragraph.AddText("C"); })
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        // A 12pt superscript is set at 8pt (two thirds) and raised 4pt (a third).
        const double baseRise = 4D;
        const double runFontSize = 8D;
        int offsetY1000 = checked((int)Math.Round(offsetY * 1000D / fontProgram.UnitsPerEm, MidpointRounding.AwayFromZero));
        double positionedRise = baseRise + offsetY1000 * runFontSize / 1000D;
        string baseRiseOperator = baseRise.ToString("0.###", CultureInfo.InvariantCulture) + " Ts";
        string positionedRiseOperator = positionedRise.ToString("0.###", CultureInfo.InvariantCulture) + " Ts";
        int positionedRiseIndex = raw.IndexOf(positionedRiseOperator, StringComparison.Ordinal);
        int restoredBaseRiseIndex = raw.IndexOf(baseRiseOperator, positionedRiseIndex + positionedRiseOperator.Length, StringComparison.Ordinal);
        int normalRiseIndex = raw.IndexOf("0 Ts", restoredBaseRiseIndex + baseRiseOperator.Length, StringComparison.Ordinal);

        Assert.True(positionedRiseIndex >= 0, "Expected the shaped glyph offset to be added to the superscript rise.");
        Assert.True(restoredBaseRiseIndex > positionedRiseIndex, "Expected the superscript rise to be restored after positioned glyphs.");
        Assert.True(normalRiseIndex > restoredBaseRiseIndex, "Expected normal text to reset the restored superscript rise.");
    }

    private static IReadOnlyList<OfficeShapedGlyph> CreateGlyphMap(string text, PdfTrueTypeFontProgram fontProgram) {
        var glyphs = new List<OfficeShapedGlyph>();
        for (int index = 0; index < text.Length;) {
            int scalarStart = index;
            int scalar = ReadScalar(text, ref index);
            Assert.True(fontProgram.TryGetGlyphId(scalar, out int glyphId));
            glyphs.Add(new OfficeShapedGlyph(glyphId, char.ConvertFromUtf32(scalar), scalarStart));
        }

        return glyphs;
    }

    private static byte[] LoadTypographyFont(TypographyEvidenceCase evidence) {
        if (!string.IsNullOrEmpty(evidence.FontFileName)) {
            return File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", evidence.FontFileName));
        }
        return evidence.Name == "Hebrew"
            ? ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 0x05E9, 0x05DC, 0x05D5, 0x05DD, 0x05E2)
            : ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'C', 'a', 'f', 'e', 0x0301);
    }

    private static int ReadScalar(string text, ref int index) {
        char ch = text[index++];
        if (char.IsHighSurrogate(ch) && index < text.Length && char.IsLowSurrogate(text[index])) {
            return char.ConvertToUtf32(ch, text[index++]);
        }

        return ch;
    }

    private sealed class MappingTextShapingProvider : IOfficeTextShapingProvider {
        private readonly string _text;
        private readonly bool _isOpenTypeCff;
        private readonly IReadOnlyList<OfficeShapedGlyph> _glyphs;

        public MappingTextShapingProvider(string text, bool isOpenTypeCff, IReadOnlyList<OfficeShapedGlyph> glyphs) {
            _text = text;
            _isOpenTypeCff = isOpenTypeCff;
            _glyphs = glyphs;
        }

        public int CallCount { get; private set; }

        public OfficeTextShapingRequest? LastRequest { get; private set; }

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            if (!string.Equals(request.Text, _text, StringComparison.Ordinal)) {
                return null;
            }

            Assert.Equal(_isOpenTypeCff, request.IsOpenTypeCff);
            Assert.NotEmpty(request.FontData);
            Assert.False(string.IsNullOrWhiteSpace(request.FontName));
            CallCount++;
            LastRequest = request;
            return new OfficeTextShapingResult(_glyphs);
        }
    }

    private sealed class DirectionRecordingTextShapingProvider : IOfficeTextShapingProvider {
        private readonly string _text;
        private readonly IReadOnlyList<OfficeShapedGlyph> _glyphs;

        internal DirectionRecordingTextShapingProvider(string text, IReadOnlyList<OfficeShapedGlyph> glyphs) {
            _text = text;
            _glyphs = glyphs;
        }

        internal List<OfficeTextShapingRequest> Requests { get; } = new();

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            if (!string.Equals(request.Text, _text, StringComparison.Ordinal)) return null;
            Requests.Add(request);
            return new OfficeTextShapingResult(_glyphs, request.Direction);
        }
    }

    private sealed class DecliningTextShapingProvider : IOfficeTextShapingProvider {
        public int CallCount { get; private set; }

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            CallCount++;
            return null;
        }
    }
}
