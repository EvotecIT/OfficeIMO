using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.HarfBuzz;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Drawing.HarfBuzz.Tests;

public sealed class OfficeHarfBuzzTextShapingProviderTests {
    [Fact]
    public void ShapesTheSameTextUsingItsSuppliedParagraphLevels() {
        var provider = OfficeHarfBuzzTextShapingProvider.Instance;
        byte[] font = File.ReadAllBytes(FontPath("OpenSans-Bold.ttf"));
        OfficeFontFace face = Assert.Single(new OfficeFontFaceCollection().Add("Open Sans", font).Faces);

        string VisualOrder(byte[]? levels) {
            OfficeTextShapingResult? result = provider.ShapeText(new OfficeTextShapingRequest(
                "!5", "Open Sans", font, false, face.Program.UnitsPerEm, OfficeTextDirection.LeftToRight, null,
                default, fontCollectionIndex: null, variationCoordinates: null, cloneFontData: false,
                paragraphBidiLevels: levels));
            Assert.NotNull(result);
            return string.Concat(result.Glyphs.Select(glyph => glyph.UnicodeText));
        }

        Assert.Equal("!5", VisualOrder(null));
        Assert.Equal("5!", VisualOrder(new byte[] { 1, 2 }));
        Assert.Equal("!5", VisualOrder(null));
    }

    [Fact]
    public void ShapesTheSharedCrossRendererTypographyCorpus() {
        Assert.Equal(OfficeTextShapingBackend.HarfBuzz,
            ((IOfficeTextShapingProviderMetadata)OfficeHarfBuzzTextShapingProvider.Instance).Backend);

        foreach (TypographyEvidenceCase evidence in TypographyEvidenceCorpus.Cases) {
            byte[] fontData = LoadFontData(evidence);
            OfficeFontFace face = Assert.Single(new OfficeFontFaceCollection()
                .Add(evidence.Family, fontData).Faces);
            Assert.True(face.Program.HasGlyphs(evidence.Text), evidence.Name);

            OfficeTextShapingResult? shaped = OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
                    evidence.Text,
                    evidence.Family,
                    face.Program.GetFontDataForShaping(),
                    face.Program.IsOpenTypeCff,
                    face.Program.UnitsPerEm,
                    evidence.Direction,
                    evidence.Language));
            Assert.Equal(evidence.HarfBuzzShapingExpected, shaped != null);
            if (shaped == null) continue;
            OfficeTextShapingResult result = shaped;

            Assert.Equal(evidence.Direction, result.Direction);
            Assert.NotEmpty(result.Glyphs);
            Assert.All(result.Glyphs, glyph => Assert.True(glyph.GlyphId > 0, evidence.Name));
            Assert.All(result.Glyphs, glyph =>
                Assert.Equal(glyph.UnicodeText,
                    evidence.Text.Substring(glyph.TextIndex, glyph.UnicodeText.Length)));
            if (evidence.Direction == OfficeTextDirection.TopToBottom) {
                Assert.All(result.Glyphs, glyph => Assert.NotEqual(0, glyph.AdvanceHeight));
                Assert.True(Math.Abs(result.Glyphs.Sum(glyph => glyph.AdvanceHeight ?? 0)) > 0);
            }
        }
    }

    [Fact]
    public void VerticalCjkUsesHarfBuzzAdvancesInRasterAndMarksSvgAsBrowserNative() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadFontData(evidence);
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D, new OfficeFontInfo(evidence.Family, 36D));

        var diagnostics = new List<OfficeDiagnostic>();
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            TextShapingProvider = OfficeHarfBuzzTextShapingProvider.Instance,
            TextShapingLanguage = evidence.Language,
            DiagnosticSink = diagnostics,
            DiagnosticSource = evidence.Name
        });
        (int width, int height) = InkSize(raster);

        Assert.True(height > width, $"Expected vertical ink, got {width}x{height}.");
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.TextShapingFallback);

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        var text = Assert.Single(XDocument.Parse(svg).Descendants(), element => element.Name.LocalName == "text");
        Assert.Equal(evidence.Text, text.Value);
        Assert.Equal("vertical-rl", text.Attribute("writing-mode")?.Value);
        Assert.Equal("start", text.Attribute("text-anchor")?.Value);
        Assert.Equal("browser-native", text.Attribute("data-officeimo-shaping-backend")?.Value);
    }

    [Fact]
    public void VerticalCjkPdfUsesShapedGlyphPositionsAndPassesStrictLossPolicy() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadFontData(evidence);
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D, new OfficeFontInfo(evidence.Family, 36D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                }
            }
            .ReportDiagnosticsTo(report, "HarfBuzz vertical PDF")
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .Language(evidence.Language)
            .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance);

        byte[] pdf = PdfDocument.Create(
                document => document.Content(content => content.Canvas(
                    canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)))), options)
            .ToBytes();
        string raw = System.Text.Encoding.ASCII.GetString(pdf);
        string extracted = PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Contains(evidence.Text, extracted, StringComparison.Ordinal);
        Assert.Contains("/ActualText", raw, StringComparison.Ordinal);
        Assert.True(raw.Split(new[] { " Tm" }, StringSplitOptions.None).Length > evidence.Text.Length);
        Assert.DoesNotContain(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback");
        report.ThrowIfLoss();
    }

    [Fact]
    public void JapanesePdfPositionsSubstitutedVerticalGlyphsAtProviderYAdvances() {
        const string value = "日本語（例）。";
        const string family = "Noto Sans JP";
        const double size = 20D;
        byte[] fontData = File.ReadAllBytes(FontPath("NotoSansJP-OfficeIMO-Common.ttf"));
        OfficeFontFace face = Assert.Single(new OfficeFontFaceCollection().Add(family, fontData).Faces);
        OfficeTextShapingResult Shape(OfficeTextDirection direction) =>
            Assert.IsType<OfficeTextShapingResult>(OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(
                new OfficeTextShapingRequest(value, family, face.Program.GetFontDataForShaping(),
                    face.Program.IsOpenTypeCff, face.Program.UnitsPerEm, direction, "ja")));
        OfficeTextShapingResult verticalResult = Shape(OfficeTextDirection.TopToBottom);
        OfficeShapedGlyph[] vertical = verticalResult.Glyphs.ToArray();
        OfficeShapedGlyph[] horizontal = Shape(OfficeTextDirection.LeftToRight).Glyphs.ToArray();
        Assert.Equal(value.Length, vertical.Length);
        Assert.All(vertical, glyph => Assert.True(glyph.AdvanceHeight < 0));
        Assert.All(vertical, glyph => Assert.True(glyph.AdvanceWidth.HasValue));
        Assert.Contains(new[] { 3, 5, 6 }, index => vertical[index].GlyphId != horizontal[index].GlyphId);

        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(family, fontData)
            .AddVerticalText(value, 20D, 10D, 80D, 160D, new OfficeFontInfo(family, size));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                }
            }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, fontData))
            .Language("ja")
            .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance)
            .ReportDiagnosticsTo(report, "Japanese vertical glyphs");
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Canvas(
            canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(180D)))), options).ToBytes();
        string? evidencePath = Environment.GetEnvironmentVariable("OFFICEIMO_VERTICAL_PDF_EVIDENCE");
        if (!string.IsNullOrEmpty(evidencePath)) File.WriteAllBytes(evidencePath, pdf);
        string raw = System.Text.Encoding.ASCII.GetString(pdf);
        string visibleText = string.Join("\n", Regex.Matches(raw, @"(?s)\bBT\b(?<body>.*?)\bET\b")
            .Cast<Match>()
            .Select(block => block.Groups["body"].Value)
            .Where(body => !Regex.IsMatch(body, @"\b3\s+Tr\b")));
        MatchCollection positions = Regex.Matches(visibleText,
            @"(?m)^1 0 0 1 (-?[0-9.]+) (-?[0-9.]+) Tm\r?\n<([0-9A-F]{4})> Tj$");
        Assert.Equal(vertical.Length, positions.Count);

        double penX = 60D;
        var outlineFont = Assert.IsAssignableFrom<IOfficeBoundedFontProgram>(face.Program);
        double inkTop = outlineFont.GetShapedTextContoursBounded(value, verticalResult, 0D, 0D,
                size, 100_000, default)
            .SelectMany(contour => contour).Min(point => point.Y);
        double penY = 170D + Math.Min(0D, inkTop);
        for (int index = 0; index < vertical.Length; index++) {
            OfficeShapedGlyph glyph = vertical[index];
            Match position = positions[index];
            Assert.Equal(glyph.GlyphId, int.Parse(position.Groups[3].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture));
            double x = double.Parse(position.Groups[1].Value, CultureInfo.InvariantCulture);
            double y = double.Parse(position.Groups[2].Value, CultureInfo.InvariantCulture);
            Assert.InRange(Math.Abs(x - (penX + glyph.OffsetX * size / face.Program.UnitsPerEm)), 0D, 0.01D);
            Assert.InRange(Math.Abs(y - (penY + glyph.OffsetY * size / face.Program.UnitsPerEm)), 0D, 0.01D);
            penX += glyph.AdvanceWidth!.Value * size / face.Program.UnitsPerEm;
            penY += glyph.AdvanceHeight!.Value * size / face.Program.UnitsPerEm;
        }

        Assert.Contains("/Identity-H", raw, StringComparison.Ordinal);
        Assert.Contains("/ActualText", raw, StringComparison.Ordinal);
        Assert.Equal(value, PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Trim());
        Assert.DoesNotContain(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback");
        report.ThrowIfLoss();
    }

    [Fact]
    public void VerticalTextInsideLogicalDrawingKeepsNativePositionsAndOneExtraction() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadFontData(evidence);
        var paint = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 36D));
        var drawing = new OfficeDrawing(120D, 180D)
            .AddActualTextDrawing(evidence.Text, paint, 60D, 10D);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance)
            .ReportDiagnosticsTo(report, "Logical vertical drawing");

        byte[] pdf = PdfDocument.Create(
            document => document.Content(content => content.Drawing(drawing)), options).ToBytes();

        Assert.Equal(evidence.Text, PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Trim());
        Assert.DoesNotContain(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback");
        report.ThrowIfLoss();
    }

    [Fact]
    public void TaggedFigureWithoutLogicalTextWrapperKeepsDiagnosedVerticalFallback() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadFontData(evidence);
        var drawing = new OfficeDrawing(120D, 180D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text, 20D, 10D, 80D, 160D,
                new OfficeFontInfo(evidence.Family, 36D));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(evidence.Family, fontData))
            .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance)
            .ReportDiagnosticsTo(report, "Tagged vertical drawing");

        byte[] pdf = PdfDocument.Create(document => document.Content(content =>
                content.Drawing(drawing, style: new PdfDrawingStyle {
                    AlternativeText = "Japanese text figure"
                })), options)
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains("/Figure << /Alt", System.Text.Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
        Assert.Single(report.Diagnostics, diagnostic =>
            diagnostic.Code == "vertical-text-stacked-fallback" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void VerticalCjkIsClippedToItsDeclaredTextBoxAcrossRasterAndSvg() {
        TypographyEvidenceCase evidence = Assert.Single(
            TypographyEvidenceCorpus.Cases,
            item => item.Direction == OfficeTextDirection.TopToBottom);
        byte[] fontData = LoadFontData(evidence);
        var drawing = new OfficeDrawing(100D, 100D)
            .AddFont(evidence.Family, fontData)
            .AddVerticalText(evidence.Text + evidence.Text, 30D, 15D, 40D, 24D,
                new OfficeFontInfo(evidence.Family, 36D));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            TextShapingProvider = OfficeHarfBuzzTextShapingProvider.Instance,
            TextShapingLanguage = evidence.Language
        });
        var painted = new List<(int X, int Y)>();
        for (int y = 0; y < raster.Height; y++) {
            for (int x = 0; x < raster.Width; x++) {
                if (raster.GetPixel(x, y).A != 0) painted.Add((x, y));
            }
        }

        Assert.NotEmpty(painted);
        Assert.All(painted, pixel => {
            Assert.InRange(pixel.X, 30, 69);
            Assert.InRange(pixel.Y, 15, 38);
        });

        XDocument svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
        XElement clipPath = Assert.Single(svg.Descendants(), element => element.Name.LocalName == "clipPath");
        XElement rectangle = Assert.Single(clipPath.Elements(), element => element.Name.LocalName == "rect");
        Assert.Equal("30", rectangle.Attribute("x")?.Value);
        Assert.Equal("15", rectangle.Attribute("y")?.Value);
        Assert.Equal("40", rectangle.Attribute("width")?.Value);
        Assert.Equal("24", rectangle.Attribute("height")?.Value);
        XElement clippedGroup = Assert.Single(svg.Descendants(), element =>
            element.Name.LocalName == "g" && element.Attribute("clip-path") != null);
        Assert.Contains(clipPath.Attribute("id")!.Value, clippedGroup.Attribute("clip-path")!.Value, StringComparison.Ordinal);
        Assert.Equal(evidence.Text + evidence.Text,
            Assert.Single(clippedGroup.Descendants(), element => element.Name.LocalName == "text").Value);
    }

    [Fact]
    public void PdfUaDevanagariConjunctsMapEveryPaintedGlyphToUnicode() {
        const string family = "Noto Sans Devanagari";
        const string text = "सभी निर्धारित जाँचें सफल रहीं। दो अनुवर्ती कार्य शेष हैं।";
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, File.ReadAllBytes(FontPath("NotoSansDevanagari-Regular.ttf"))))
            .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance)
            .PdfUa(PdfComplianceProfile.PdfUa1, "hi");
        PdfDocument document = PdfDocument.Create(pdf => pdf.Content(content =>
            content.Paragraph(paragraph => paragraph.AddText(text).FontFamily(family))), options);
        document.UpdateProperties(new PdfDocumentProperties { Title = "Devanagari conjuncts" });

        string pdf = System.Text.Encoding.GetEncoding("ISO-8859-1").GetString(document.ToBytes());

        // The document paints with one Identity-H font, so every shown code is a two-byte glyph code.
        var shown = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Match show in Regex.Matches(pdf, @"<([0-9A-Fa-f]+)>\s*Tj|\[([^\]]*)\]\s*TJ")) {
            string strings = show.Groups[1].Success ? "<" + show.Groups[1].Value + ">" : show.Groups[2].Value;
            foreach (Match hex in Regex.Matches(strings, "<([0-9A-Fa-f]+)>")) {
                Assert.Equal(0, hex.Groups[1].Value.Length % 4);
                for (int index = 0; index < hex.Groups[1].Value.Length; index += 4) shown.Add(hex.Groups[1].Value.Substring(index, 4));
            }
        }
        var mapped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Match block in Regex.Matches(pdf, @"beginbfchar(.*?)endbfchar", RegexOptions.Singleline)) {
            foreach (Match entry in Regex.Matches(block.Groups[1].Value, @"<([0-9A-Fa-f]{4})>\s*<([0-9A-Fa-f]+)>")) {
                Assert.NotEqual(0, entry.Groups[2].Value.Length);
                mapped.Add(entry.Groups[1].Value);
            }
        }

        Assert.NotEmpty(shown);
        Assert.Empty(shown.Where(code => !mapped.Contains(code)));
        Assert.Equal(text, PdfDocument.Load(new System.IO.MemoryStream(System.Text.Encoding.GetEncoding("ISO-8859-1").GetBytes(pdf))).ExtractText().Trim());
    }

    private static (int Width, int Height) InkSize(OfficeRasterImage image) {
        int minX = image.Width, minY = image.Height, maxX = -1, maxY = -1;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                if (image.GetPixel(x, y).A == 0) continue;
                minX = Math.Min(minX, x); minY = Math.Min(minY, y);
                maxX = Math.Max(maxX, x); maxY = Math.Max(maxY, y);
            }
        }
        Assert.True(maxX >= minX && maxY >= minY);
        return (maxX - minX + 1, maxY - minY + 1);
    }

    private static byte[] LoadFontData(TypographyEvidenceCase evidence) {
        if (!string.IsNullOrEmpty(evidence.FontFileName)) return File.ReadAllBytes(FontPath(evidence.FontFileName));
        return evidence.Name == "Hebrew"
            ? ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 0x05E9, 0x05DC, 0x05D5, 0x05DD, 0x05E2)
            : ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'C', 'a', 'f', 'e', 0x0301);
    }

    [Fact]
    public void RenderingProfileAppliesHarfBuzzToSharedExportOptions() {
        OfficeRenderingProfile profile = OfficeHarfBuzzRenderingProfile.Create(language: " ar ");
        var options = new OfficeImageExportOptions();

        options.RenderingProfile(profile);

        Assert.Equal("officeimo-harfbuzz", profile.Name);
        Assert.Same(OfficeHarfBuzzTextShapingProvider.Instance, options.TextShapingProvider);
        Assert.Equal("ar", options.TextShapingLanguage);
    }

    [Fact]
    public void ShapesLatinLigaturesWithLogicalClusterMappings() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var request = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en");

        OfficeTextShapingResult result = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));

        Assert.NotEmpty(result.Glyphs);
        Assert.True(result.Glyphs.Count < text.Length);
        Assert.All(result.Glyphs, glyph => {
            Assert.InRange(glyph.TextIndex, 0, text.Length - 1);
            Assert.Equal(
                glyph.UnicodeText,
                text.Substring(glyph.TextIndex, glyph.UnicodeText.Length));
        });
        Assert.Contains(result.Glyphs, glyph => glyph.UnicodeText.Length > 1);
    }

    [Fact]
    public void ShapesArabicWithPositionedVisualGlyphsAndLogicalText() {
        const string text = "سلام";
        byte[] fontData = File.ReadAllBytes(FontPath("NotoSansArabic-Regular.ttf"));
        var request = new OfficeTextShapingRequest(
            text,
            "Noto Sans Arabic",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 1000,
            OfficeTextDirection.RightToLeft,
            "ar");

        OfficeTextShapingResult result = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));

        Assert.NotEmpty(result.Glyphs);
        Assert.All(result.Glyphs, glyph => {
            Assert.True(glyph.GlyphId > 0);
            Assert.NotEmpty(glyph.UnicodeText);
            Assert.InRange(glyph.TextIndex, 0, text.Length - 1);
        });
        Assert.Equal(
            text.OrderBy(static character => character),
            result.Glyphs.SelectMany(static glyph => glyph.UnicodeText).Distinct().OrderBy(static character => character));
    }

    [Fact]
    public void ShapesOpenTypeCffFontsThroughTheSameProviderContract() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("SourceSerif4-Regular.otf"));
        var request = new OfficeTextShapingRequest(
            text,
            "Source Serif 4",
            fontData,
            isOpenTypeCff: true,
            unitsPerEm: 1000,
            OfficeTextDirection.LeftToRight,
            "en");

        OfficeTextShapingResult result = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));

        Assert.NotEmpty(result.Glyphs);
        Assert.All(result.Glyphs, glyph => {
            Assert.True(glyph.GlyphId > 0);
            Assert.NotEmpty(glyph.UnicodeText);
            Assert.InRange(glyph.TextIndex, 0, text.Length - 1);
        });
    }

    [Theory]
    [InlineData("Noto Devanagari", "NotoSansDevanagari-Regular.ttf", "नमस्ते दुनिया", OfficeTextDirection.LeftToRight, "hi")]
    [InlineData("Noto CJK", "NotoSansSC-BaselineSubset.ttf", "永字国", OfficeTextDirection.LeftToRight, "zh")]
    [InlineData("Noto Emoji", "NotoEmoji-VariableFont_wght.ttf", "😀🚀🌍", OfficeTextDirection.LeftToRight, "und")]
    public void ShapesPortableScriptCorpusWithFirstPartyFontPrograms(
        string family,
        string fileName,
        string text,
        OfficeTextDirection direction,
        string language) {
        byte[] fontData = File.ReadAllBytes(FontPath(fileName));
        OfficeFontFace face = Assert.Single(new OfficeFontFaceCollection().Add(family, fontData).Faces);
        Assert.True(face.Program.HasGlyphs(text));

        OfficeTextShapingResult result = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
                text,
                family,
                face.Program.GetFontDataForShaping(),
                face.Program.IsOpenTypeCff,
                face.Program.UnitsPerEm,
                direction,
                language)));

        Assert.NotEmpty(result.Glyphs);
        Assert.All(result.Glyphs, glyph => Assert.True(glyph.GlyphId > 0));
        Assert.NotEmpty(face.Program.GetTextContours(text, 0D, 0D, 24D));
    }

    [Fact]
    public void ReusesTheCachedNativeFontAcrossRepeatedShapes() {
        const string text = "office affinity efficient";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var request = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en");

        OfficeTextShapingResult first = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));
        string expected = GlyphSignature(first);

        for (int iteration = 0; iteration < 250; iteration++) {
            OfficeTextShapingResult current = Assert.IsType<OfficeTextShapingResult>(
                OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));
            Assert.Same(first, current);
            Assert.Equal(expected, GlyphSignature(current));
        }
    }

    [Fact]
    public void CachedShapeResultsRespectUnitsPerEm() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var fontCacheKey = new object();
        var smaller = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 1024,
            OfficeTextDirection.LeftToRight,
            "en",
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey);
        var larger = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en",
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey);

        OfficeTextShapingResult smallerResult = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(smaller));
        OfficeTextShapingResult largerResult = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(larger));

        Assert.NotSame(smallerResult, largerResult);
        int expectedLargerAdvance = smallerResult.Glyphs.Sum(static glyph => glyph.AdvanceWidth ?? 0) * 2;
        Assert.InRange(
            largerResult.Glyphs.Sum(static glyph => glyph.AdvanceWidth ?? 0),
            expectedLargerAdvance - 1,
            expectedLargerAdvance + 1);
    }

    [Fact]
    public void ExplicitOpenTypeFeaturesAreAppliedAndCachedSeparately() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var fontCacheKey = new object();
        var defaultRequest = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en",
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey);
        var withoutLigatures = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en",
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey,
            featureSettings: OfficeTextFeatureSettings.Default.With("liga", 0));

        OfficeTextShapingResult defaultResult = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(defaultRequest));
        OfficeTextShapingResult disabledResult = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(withoutLigatures));
        OfficeTextShapingResult cachedDisabledResult = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(withoutLigatures));

        Assert.True(defaultResult.Glyphs.Count < text.Length);
        Assert.Equal(text.Length, disabledResult.Glyphs.Count);
        Assert.NotEqual(GlyphSignature(defaultResult), GlyphSignature(disabledResult));
        Assert.Same(disabledResult, cachedDisabledResult);
    }

    [Fact]
    public void OversizedLanguageHintsFallBackWithoutFragmentingTheCache() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var provider = new OfficeHarfBuzzTextShapingProvider();
        var fontCacheKey = new object();
        var withoutLanguage = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            language: null,
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey);
        var oversizedLanguage = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            new string('a', 256),
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey);

        OfficeTextShapingResult first = Assert.IsType<OfficeTextShapingResult>(provider.ShapeText(withoutLanguage));
        OfficeTextShapingResult second = Assert.IsType<OfficeTextShapingResult>(provider.ShapeText(oversizedLanguage));

        Assert.Same(first, second);
    }

    [Fact]
    public void LanguageInterningIsNormalizedAndSharedAcrossProviders() {
        const string text = "office";
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var provider = new OfficeHarfBuzzTextShapingProvider();
        var fontCacheKey = new object();
        OfficeTextShapingResult normalized = ShapeWithLanguage(provider, fontData, fontCacheKey, text, " EN ");
        Assert.Same(normalized, ShapeWithLanguage(provider, fontData, fontCacheKey, text, "en"));

        for (int index = 1; index < OfficeHarfBuzzTextShapingProvider.MaxInternedLanguagesPerProcess / 4; index++) {
            ShapeWithLanguage(provider, fontData, fontCacheKey, text, $"x-{index:x4}");
        }

        OfficeTextShapingResult overflow = ShapeWithLanguage(provider, fontData, fontCacheKey, text, "x-overflow");
        Assert.Same(overflow, ShapeWithLanguage(provider, fontData, fontCacheKey, text, "x-overflow"));
    }

    [Fact]
    public void NewLanguageHintsFallBackAfterTheProcessCacheFills() {
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var provider = new OfficeHarfBuzzTextShapingProvider();
        var fontCacheKey = new object();
        OfficeTextShapingResult inferred = ShapeWithLanguage(provider, fontData, fontCacheKey, "office", null);
        for (int index = 0; index < OfficeHarfBuzzTextShapingProvider.MaxInternedLanguagesPerProcess; index++) {
            ShapeWithLanguage(provider, fontData, fontCacheKey, "office", $"q-{index:x4}");
        }

        Assert.Same(inferred, ShapeWithLanguage(provider, fontData, fontCacheKey, "office", "q-after"));
    }

    [Fact]
    public void OversizedShapeResultsAreNotRetained() {
        string text = new string('a', 4097);
        byte[] fontData = File.ReadAllBytes(FontPath("Carlito-Regular.ttf"));
        var request = new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            "en");

        OfficeTextShapingResult first = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));
        OfficeTextShapingResult second = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));

        Assert.NotSame(first, second);
        Assert.Equal(GlyphSignature(first), GlyphSignature(second));
    }

    [Theory]
    [InlineData("Roboto Flex", "RobotoFlex.ttf", false, "A", "wght", 900F)]
    [InlineData("Adobe Variable CFF2", "AdobeVFPrototype-Subset.otf", true, "$", "wght", 700F)]
    public void ShapesTheSameSelectedVariableInstanceAsFirstPartyMetrics(
        string family,
        string fileName,
        bool isCff,
        string text,
        string axis,
        float value) {
        byte[] data = File.ReadAllBytes(FontPath(fileName));
        var fonts = new OfficeFontFaceCollection {
            FontVariationResolver = _ => new Dictionary<string, float> { [axis] = value }
        };
        fonts.Add(family, data);
        OfficeFontFace face = Assert.Single(fonts.Faces);
        Assert.Equal(isCff, face.Program.IsOpenTypeCff);
        Assert.True(face.Program.TryGetGlyphMetrics(text[0], out int expectedGlyph, out int expectedAdvance));

        var coordinates = new Dictionary<string, float> { [axis] = value };
        var request = new OfficeTextShapingRequest(
            text,
            family,
            data,
            isCff,
            face.Program.UnitsPerEm,
            OfficeTextDirection.LeftToRight,
            "en",
            fontCollectionIndex: null, variationCoordinates: coordinates, cancellationToken: default);
        coordinates[axis] = value == 700F ? 100F : 400F;

        OfficeTextShapingResult result = Assert.IsType<OfficeTextShapingResult>(
            OfficeHarfBuzzTextShapingProvider.Instance.ShapeText(request));

        OfficeShapedGlyph glyph = Assert.Single(result.Glyphs);
        Assert.Equal(expectedGlyph, glyph.GlyphId);
        Assert.Equal(expectedAdvance, glyph.AdvanceWidth);
        Assert.Equal(value, request.VariationCoordinates[axis]);
    }

    private static string GlyphSignature(OfficeTextShapingResult result) =>
        string.Join(
            "|",
            result.Glyphs.Select(static glyph =>
                $"{glyph.GlyphId}:{glyph.TextIndex}:{glyph.UnicodeText}:{glyph.AdvanceWidth}:{glyph.OffsetX}:{glyph.OffsetY}"));

    private static OfficeTextShapingResult ShapeWithLanguage(
        OfficeHarfBuzzTextShapingProvider provider,
        byte[] fontData,
        object fontCacheKey,
        string text,
        string? language) =>
        Assert.IsType<OfficeTextShapingResult>(provider.ShapeText(new OfficeTextShapingRequest(
            text,
            "Carlito",
            fontData,
            isOpenTypeCff: false,
            unitsPerEm: 2048,
            OfficeTextDirection.LeftToRight,
            language,
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            fontProgramCacheKey: fontCacheKey)));

    private static string FontPath(string fileName) =>
        Path.Combine(AppContext.BaseDirectory, "Fonts", fileName);
}
