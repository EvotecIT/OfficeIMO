using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointTextFittingRegressionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StoredNormalFitScalesAllRunsAndReducesOnlyPercentageLeading(bool absoluteLeading) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = CreateBox(presentation, "FIRST\nSECOND", 220, 140);
        box.Paragraphs[0].Runs[0].FontSize = global::OfficeIMO.OfficeLength.Points(24);
        box.Paragraphs[0].Runs[0].Hyperlink("https://officeimo.com/text-fitting");
        {
            PowerPointTextRun run = box.Paragraphs[0].AddText("TAIL"); run.FontSize = global::OfficeIMO.OfficeLength.Points(16); run.Bold = true;
        }
        if (absoluteLeading) box.Paragraphs[0].LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(30));
        else box.Paragraphs[0].LineSpacing = OfficeLineSpacing.Multiple(1.2D);
        box.TextAutoFit(PowerPointTextAutoFit.Normal, new PowerPointTextAutoFitOptions(50, 20));

        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 220, 140, diagnostics);
        var text = Assert.IsType<OfficeDrawingRichText>(Assert.Single(drawing.Elements));
        Assert.Equal(new[] { 12D, 12D, 12D, 8D }, text.Runs.Select(run => run.FontSize.ToPoints()));
        var layout = OfficeDrawingTextLayout.Create(text, text.Width, text.Height,
            (value, size, _, _) => (value?.Length ?? 0) * size / 2D);
        // 120% less the 20% reduction is single spacing: 1.2 times the largest text on each line.
        Assert.All(layout.Lines, line => Assert.Equal(absoluteLeading ? 30D : 14.4D, line.LineHeight, 6));
        Assert.Equal("https://officeimo.com/text-fitting", text.Runs[0].LinkUri);
        Assert.True(text.Runs[3].Bold);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");
        Assert.Equal(24, box.Paragraphs[0].Runs[0].FontSize?.ToPoints());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingNormalFontScaleFitsCompleteParagraphFlow(bool storedReduction) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = CreateBox(presentation, "FIRST", 120, 45);
        box.Paragraphs[0].SpacingAfter = global::OfficeIMO.OfficeLength.Points(3);
        box.AddParagraph("SECOND");
        box.AddParagraph("THIRD");
        box.TextAutoFit(PowerPointTextAutoFit.Normal,
            new PowerPointTextAutoFitOptions(lineSpaceReductionPercent: storedReduction ? 20 : null));
        string source = box.ReadFixtureTextBodyXml();

        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 120, 45, diagnostics);
        Assert.Equal(45D, drawing.Height);
        Assert.Equal(3, drawing.Elements.Count);
        Assert.All(drawing.Elements, element => {
            var text = Assert.IsType<OfficeDrawingRichText>(element);
            Assert.InRange(Assert.Single(text.Runs).FontSize.ToPoints(), 1D, 23.99D);
            Assert.True(text.Y + text.Height <= 45.02D);
        });
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");
        Assert.Equal(source, box.ReadFixtureTextBodyXml());
    }

    [Fact]
    public void MissingNormalScaleRewrapsToFitHeightWithoutShrinkingTextThatAlreadyFits() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = CreateBox(presentation, "ALPHA BETA GAMMA DELTA EPSILON ZETA", 110, 45);
        box.TextAutoFit = PowerPointTextAutoFit.Normal;
        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 110, 45, diagnostics);
        Assert.True(Assert.IsType<OfficeDrawingRichText>(Assert.Single(drawing.Elements)).Runs[0].FontSize.ToPoints() < 24D);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");

        var fits = CreateBox(presentation, "FITS", 220, 80);
        fits.TextAutoFit = PowerPointTextAutoFit.Normal;
        drawing = Draw(fits, 220, 80, new List<OfficeDiagnostic>());
        Assert.Equal(24D, Assert.IsType<OfficeDrawingRichText>(Assert.Single(drawing.Elements)).Runs[0].FontSize.ToPoints());
    }

    [Theory]
    [InlineData(PowerPointTextAutoFit.None)]
    [InlineData(PowerPointTextAutoFit.Normal)]
    public void FixedFrameOverflowRetainsEveryParagraphAndReportsOverflowWithoutClaimingOmission(PowerPointTextAutoFit mode) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(300));
        var box = CreateBox(presentation, "FIRST", 220, 15);
        box.AddParagraph("SECOND");
        box.AddParagraph("LAST");
        box.FillColor = OfficeColor.Parse("1264A3");
        box.TextAutoFit(mode, mode == PowerPointTextAutoFit.Normal ? new PowerPointTextAutoFitOptions(100, 0) : null);

        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 220, 15, diagnostics);
        Assert.Equal(15D, drawing.Height);
        Assert.Equal(new[] { "FIRST", "SECOND", "LAST" }, drawing.Elements.Cast<OfficeDrawingRichText>().Select(text => text.PlainText));
        Assert.All(drawing.Elements.Cast<OfficeDrawingRichText>(), text => Assert.Equal(24D, text.Runs[0].FontSize.ToPoints()));
        var overflow = Assert.Single(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");
        Assert.Equal(OfficeConversionLossKind.None, overflow.LossKind);
        Assert.True(drawing.Elements.Cast<OfficeDrawingRichText>().Last().Y > drawing.Height);

        var options = new PowerPointPdfExportOptions();
        var conversion = presentation.ConvertToPdfWithEvidence(options);
        byte[] bytes = conversion.ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Contains("FIRSTSECONDLAST", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.DoesNotContain("...", pdf.GetPage(1).Text, StringComparison.Ordinal);
        var warning = Assert.Single(conversion.Warnings, item => item.Code == "text-box-overflow");
        Assert.Equal(OfficeIMO.Pdf.PdfLayoutDiagnosticKind.Overflow, warning.LayoutDiagnostic!.Kind);
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        var frame = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0].ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.InRange(frame.Shape.Width, 219.99D, 220.01D);
        Assert.InRange(frame.Shape.Height, 14.99D, 15.01D);
    }

    [Fact]
    public void ShapeFitGrowsExportedFrameAndKeepsSourceGeometryAndFontSizes() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = CreateBox(presentation, "FIRST", 220, 15);
        box.AddParagraph("SECOND");
        box.AddParagraph("LAST");
        box.FillColor = OfficeColor.Parse("1264A3");
        box.TextAutoFit = PowerPointTextAutoFit.Shape;
        byte[] source = box.XmlElement.OuterXml();
        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 220, 15, diagnostics);
        Assert.InRange(drawing.Height, 86.39D, 86.41D); // Three 24 pt lines at 1.2 times their size.
        Assert.Equal(220D, drawing.Width);
        Assert.All(drawing.Elements.Cast<OfficeDrawingRichText>(), text => Assert.Equal(24D, text.Runs[0].FontSize.ToPoints()));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");
        Assert.Equal(source, box.XmlElement.OuterXml());

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Contains("FIRSTSECONDLAST", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.InRange(letter.FontSize, 23.9D, 24.1D));
        var frame = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0].ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.InRange(frame.Shape.Width, 219.99D, 220.01D);
        Assert.InRange(frame.Shape.Height, drawing.Height - 0.01D, drawing.Height + 0.01D);
    }

    [Theory]
    [InlineData("upArrow", false)] // no width: one line
    [InlineData("rightArrow", true)] // no height: wrapped in the whole frame
    public void TextOfAnArrowWithoutAShaftIsCenteredInItsFrame(string preset, bool wraps) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = presentation.AddSlide().AddTextShape(OfficePresetShapeType.Rectangle, "Hello wide world with some more words that need several lines",
            OfficeIMO.OfficeLength.Points(300), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(150), OfficeIMO.OfficeLength.Points(180));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        using var stream = new MemoryStream();
        presentation.Save(stream);
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry("ppt/slides/slide1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            string changed = System.Text.RegularExpressions.Regex.Replace(xml, "<a:prstGeom prst=\"rect\">.*?</a:prstGeom>",
                "<a:prstGeom prst=\"" + preset + "\"><a:avLst><a:gd name=\"adj1\" fmla=\"val 0\"/><a:gd name=\"adj2\" fmla=\"val 50000\"/></a:avLst></a:prstGeom>");
            changed = System.Text.RegularExpressions.Regex.Replace(changed, "<a:bodyPr[^>]*/>|<a:bodyPr[^>]*>.*?</a:bodyPr>", "<a:bodyPr anchor=\"ctr\"/>");
            changed = changed.Replace("<a:p><a:r>", "<a:p><a:pPr algn=\"ctr\"/><a:r>");
            Assert.Contains("algn=\"ctr\"", changed, StringComparison.Ordinal);
            Assert.Contains(preset, changed, StringComparison.Ordinal);
            using var writer = new StreamWriter(archive.CreateEntry("ppt/slides/slide1.xml").Open());
            writer.Write(changed);
        }
        stream.Position = 0;
        using var loaded = PowerPointDocument.Load(stream);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(loaded.ConvertToPdfWithEvidence().ToBytes());
        var page = pdf.GetPage(1);
        var letters = page.Letters.Where(letter => letter.Value.Trim().Length > 0).ToList();
        Assert.Equal(wraps, letters.Select(letter => Math.Round(letter.StartBaseLine.Y)).Distinct().Count() > 1);
        Assert.InRange((letters.Min(letter => letter.StartBaseLine.X) + letters.Max(letter => letter.EndBaseLine.X)) / 2D, 372D, 378D);
        Assert.InRange((double)page.Height - letters.Average(letter => letter.StartBaseLine.Y), 185D, 200D);
    }

    [Fact]
    public void ShapeFitMovesTextInwardsWhenTheCornersGrow() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = presentation.AddSlide().AddTextShape(OfficePresetShapeType.RoundRectangle, "FIRST SECOND THIRD FOURTH FIFTH SIXTH", OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(15));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        box.TextAutoFit = PowerPointTextAutoFit.Shape;

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(presentation.ConvertToPdfWithEvidence().ToBytes());

        // The corners take 0.16667 of the shorter side, now the width, and text keeps clear of 0.29289 of that.
        Assert.InRange(pdf.GetPage(1).Letters.Min(letter => letter.StartBaseLine.X), 20D + 120D * 0.16667D * 0.29289D - 0.01D, 26.1D);
    }

    [Fact]
    public void ShapeFitGrowsTheNativePdfEllipseFrameAfterTextMeasurement() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = presentation.AddSlide().AddTextShape(OfficePresetShapeType.Ellipse, "FIRST", OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(220), OfficeIMO.OfficeLength.Points(15));
        box.AddParagraph("SECOND");
        box.AddParagraph("LAST");
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        box.FillColor = OfficeColor.Parse("1264A3");
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        box.TextAutoFit = PowerPointTextAutoFit.Shape;
        byte[] source = box.XmlElement.OuterXml();

        byte[] bytes = presentation.ConvertToPdfWithEvidence().ToBytes();
        var page = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0];
        var frame = Assert.Single(page.ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.InRange(frame.Shape.Width, 219.99D, 220.01D);
        // The three lines are 86.4 points high and the text area of an ellipse is 0.7071 of its height.
        Assert.InRange(frame.Shape.Height * 0.70711D, 86.39D, 88D);
        Assert.Equal("FIRSTSECONDLAST", string.Concat(page.GetTextSpans().Select(span => span.Text)));
        Assert.Equal(source, box.XmlElement.OuterXml());

        var geometryOnly = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions { Content = PowerPointPdfContent.Default & ~PowerPointPdfContent.TextBoxes });
        var geometryPage = OfficeIMO.Pdf.PdfReadDocument.Open(geometryOnly.ToBytes()).Pages[0];
        var authoredFrame = Assert.Single(geometryPage.ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.InRange(authoredFrame.Shape.Height, 14.99D, 15.01D);
        Assert.Empty(geometryPage.GetTextSpans());
    }

    [Theory]
    [InlineData(PowerPointTextAutoFit.None)]
    [InlineData(PowerPointTextAutoFit.Normal)]
    [InlineData(PowerPointTextAutoFit.Shape)]
    public void UnwrappedTextStaysOnOneLineAndShapeFitGrowsWidth(PowerPointTextAutoFit mode) {
        const string value = "UNWRAPPED TEXT STAYS COMPLETE";
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(200));
        var box = CreateBox(presentation, value, 80, 60);
        box.FillColor = OfficeColor.Parse("1264A3");
        box.TextAutoFit = mode;
        box.DisableTextWrapping();
        byte[] source = box.XmlElement.OuterXml();

        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 80, 60, diagnostics);
        var text = Assert.IsType<OfficeDrawingRichText>(Assert.Single(drawing.Elements));
        Assert.False(text.WrapText);
        Assert.Equal(value, text.PlainText);
        Assert.Equal(60D, drawing.Height);
        // Even a quarter of the size, the smallest PowerPoint takes, is too wide.
        Assert.Equal(mode != PowerPointTextAutoFit.Shape,
            diagnostics.Any(diagnostic => diagnostic.Code == "powerpoint-text-overflow"));
        if (mode == PowerPointTextAutoFit.Shape) Assert.True(drawing.Width > 80D);
        else Assert.Equal(80D, drawing.Width);
        if (mode == PowerPointTextAutoFit.Normal) Assert.InRange(text.Runs[0].FontSize.ToPoints(), 1D, 23.99D);
        else Assert.Equal(24D, text.Runs[0].FontSize.ToPoints());

        byte[] bytes = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var page = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0];
        var spans = page.GetTextSpans();
        Assert.Equal(value, string.Concat(spans.Select(span => span.Text)));
        Assert.All(spans, span => {
            Assert.True(span.IsVisible);
            Assert.InRange(Math.Abs(span.Y - spans[0].Y), 0D, 0.01D);
        });
        var frame = Assert.Single(page.ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.InRange(frame.Shape.Height, 59.99D, 60.01D);
        if (mode == PowerPointTextAutoFit.Shape) Assert.True(frame.Shape.Width > 80D);
        else Assert.InRange(frame.Shape.Width, 79.99D, 80.01D);
        Assert.Equal(source, box.XmlElement.OuterXml());
    }

    [Fact]
    public void UnwrappedShapeFitGrowsBothDimensionsForAuthoredHardBreaks() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(200));
        var box = CreateBox(presentation, "FIRST LONG LINE\nSECOND LONG LINE", 80, 10);
        box.FillColor = OfficeColor.Parse("1264A3");
        box.TextAutoFit = PowerPointTextAutoFit.Shape;
        box.DisableTextWrapping();
        byte[] source = box.XmlElement.OuterXml();
        var diagnostics = new List<OfficeDiagnostic>();
        var drawing = Draw(box, 80, 10, diagnostics);
        Assert.True(drawing.Width > 80D);
        Assert.InRange(drawing.Height, 57.59D, 57.61D);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-overflow");

        var page = OfficeIMO.Pdf.PdfReadDocument.Open(presentation.ConvertToPdfWithEvidence().ToBytes()).Pages[0];
        var spans = page.GetTextSpans();
        var first = Assert.Single(spans, span => span.Text.Contains("FIRST LONG LINE", StringComparison.Ordinal));
        var second = Assert.Single(spans, span => span.Text.Contains("SECOND LONG LINE", StringComparison.Ordinal));
        Assert.InRange(first.Y - second.Y, 28.79D, 28.81D);
        Assert.All(spans, span => Assert.Equal(24D, span.FontSize));
        var frame = Assert.Single(page.ToDrawing().Shapes,
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(18, 100, 163));
        Assert.True(frame.Shape.Width > 80D);
        Assert.InRange(frame.Shape.Height, 57.59D, 57.61D);
        Assert.Equal(source, box.XmlElement.OuterXml());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ComputedFittingObservesCancellationDuringTextMeasurement(bool unwrapped) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = CreateBox(presentation, "FIRST SECOND THIRD FOURTH FIFTH LAST", 40, 10);
        box.TextAutoFit = PowerPointTextAutoFit.Normal;
        if (unwrapped) box.DisableTextWrapping();
        using var cancellation = new CancellationTokenSource();
        int measurements = 0;
        Assert.Throws<OperationCanceledException>(() => PowerPointSlideImageRenderer.CreateTextBoxDrawing(
            box, 40, 10, new List<OfficeDiagnostic>(), (text, size, _, _) => {
                measurements++;
                cancellation.Cancel();
                return (text?.Length ?? 0) * size * 0.5D;
            }, "Helvetica", cancellation.Token));
        Assert.True(measurements > 0);
    }

    [Fact]
    public void PartlyOffLeftTextBoxRasterRetainsOverflowBeyondItsOriginalFrame() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox("OOOOOOOO",global::OfficeIMO.OfficeLength.Points(-12),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(10));
        box.AddParagraph("OOOOOOOO");
        box.FontFamily = "OverflowRaster";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        box.Color = OfficeColor.Parse("C02020");
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        box.TextAutoFit = PowerPointTextAutoFit.None;
        box.DisableTextWrapping();
        var fonts = new OfficeFontFaceCollection().Add("OverflowRaster",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont());
        var options = new PowerPointImageExportOptions {
            Scale = 0.75D, MaxRasterPixels = 16000, Content = PowerPointSlideImageContent.Shapes, // one pixel per point
            BackgroundColor = OfficeColor.White
        };
        options.RenderingProfile(new OfficeRenderingProfile("off-left-text-overflow", fonts));

        var result = slide.ToImage(options);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.Equal(160, image!.Width);
        Assert.Equal(100, image.Height);
        int paintedOverflow = 0;
        // This region is below and to the right of the original frame's visible
        // intersection with the slide (x=0..12, y=10..20).
        for (int y = 40; y < 80; y++) {
            for (int x = 24; x < 140; x++) {
                OfficeColor pixel = image.GetPixel(x, y);
                if (pixel.R > 150 && pixel.G < 80 && pixel.B < 80 && pixel.A > 0) paintedOverflow++;
            }
        }
        Assert.True(paintedOverflow > 10, "The slide clip discarded text outside the original text box frame.");
    }

    private static PowerPointTextBox CreateBox(PowerPointDocument presentation, string text, double width, double height) {
        var box = presentation.AddSlide().AddTextBox(text,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(height));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        return box;
    }

    private static OfficeDrawing Draw(PowerPointTextBox box, double width, double height, List<OfficeDiagnostic> diagnostics) =>
        PowerPointSlideImageRenderer.CreateTextBoxDrawing(box, width, height, diagnostics,
            (text, size, _, _) => (text?.Length ?? 0) * size * 0.5D, "Helvetica");
}
