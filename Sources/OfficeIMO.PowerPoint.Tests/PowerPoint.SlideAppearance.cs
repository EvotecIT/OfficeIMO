using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares slides with the PowerPoint export described in Documents/SlideAppearance/PROVENANCE.md.</summary>
public sealed class PowerPointSlideAppearanceTests {
    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SlideAppearance", "slide-appearance.pptx");

    // Points of the 960 x 540 slide, away from text, with the colours of the PowerPoint export.
    [Theory]
    [InlineData(10, "330 150 B0CEDC")] // a transparent picture fill
    [InlineData(11, "140 490 306A37; 870 70 3C8433")] // a gradient towards the edges of a rectangle, a circular gradient that starts in a corner
    [InlineData(13, "42 350 9B9B9B; 570 530 B2B2B2")] // an enlarged shadow, a cast shadow
    [InlineData(14, "360 265 7096A7")] // the shadow seen through a transparent fill
    [InlineData(16, "756 280 B2EBFE; 720 470 FAFBFC")] // a glow, a soft edge
    [InlineData(19, "594 304 51A3C9; 594 506 2A6580")] // the lit top of a wide bevel, its bottom in the shade
    [InlineData(21, "498 52 FFFFFF")] // a picture cut to an ellipse
    [InlineData(22, "90 70 ACCAD7")] // a transparent picture
    [InlineData(23, "800 110 156082; 270 330 7030A0")] // a mirrored group, the fill of a group
    [InlineData(25, "100 300 4D7A8F")] // the transparent fill of the layout over its shadow
    [InlineData(33, "422 158 4EA72E")] // a preset shape drawn in several parts
    public void ImagesAndPdfHaveTheColoursOfPowerPoint(int number, string points) {
        using PowerPointDocument presentation = PowerPointDocument.Load(Fixture);
        AssertColours(presentation.Slides[number - 1].ToImage().Bytes);

        foreach (int index in Enumerable.Range(0, presentation.Slides.Count).Where(index => index != number - 1).Reverse()) presentation.RemoveSlide(index);
        PdfDocument pdf = PdfDocument.Load(new MemoryStream(presentation.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        AssertColours(pdf.ToImages()[0].Bytes);

        void AssertColours(byte[] png) {
            foreach (string[] point in points.Split(';').Select(item => item.Trim().Split(' ')))
                AssertColour(png, int.Parse(point[0], CultureInfo.InvariantCulture), int.Parse(point[1], CultureInfo.InvariantCulture), point[2]);
        }
    }

    [Theory]
    [InlineData(12, "compound line")]
    [InlineData(17, "'reflection'")]
    [InlineData(19, "bevel")] // of metal
    [InlineData(20, "gradient, pattern or picture")]
    [InlineData(20, "curved or stretched")]
    public void WhatStaysApproximatedIsReported(int number, string part) {
        using PowerPointDocument presentation = PowerPointDocument.Load(Fixture);
        Assert.Single(presentation.Slides[number - 1].ToImage().Diagnostics, diagnostic => diagnostic.Message.IndexOf(part, StringComparison.Ordinal) >= 0
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void LettersHaveTheirShadowGlowAndOutlineAndStayText() {
        using PowerPointDocument presentation = PowerPointDocument.Load(Fixture);
        foreach (int index in Enumerable.Range(0, presentation.Slides.Count).Where(index => index != 19).Reverse()) presentation.RemoveSlide(index);
        byte[] pdf = presentation.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        foreach (byte[] png in new[] { presentation.Slides[0].ToImage().Bytes, PdfDocument.Load(new MemoryStream(pdf)).ToImages()[0].Bytes }) {
            Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
            Assert.True(Count(raster!, 60, color => color.R < 130 && Math.Abs(color.R - color.G) < 12 && Math.Abs(color.G - color.B) < 12) > 50, "shadow");
            Assert.True(Count(raster!, 280, color => color.R > 240 && color.G is > 190 and < 230 && color.B < 140) > 50, "glow");
            Assert.True(Count(raster!, 505, color => color.R > 170 && color.G < 60 && color.B < 60) > 50, "outline");
        }
        string text = PdfReadDocument.Open(pdf).ExtractText();
        Assert.Equal(8, text.Split(new[] { "Large text" }, StringSplitOptions.None).Length - 1);

        // Counts pixels in the box of one text, 180 points wide.
        static int Count(OfficeRasterImage raster, int left, Func<OfficeColor, bool> matches) {
            double scale = raster.Width / 960D;
            int count = 0;
            for (int y = (int)(130 * scale); y < 200 * scale; y++)
                for (int x = (int)(left * scale); x < (left + 180) * scale; x++)
                    if (matches(raster.GetPixel(x, y))) count++;
            return count;
        }
    }

    [Fact]
    public void GradientsBetweenTwoColoursEaseInShapesAndBackgrounds() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide shape = presentation.AddSlide(), background = presentation.AddSlide();
        var fill = OfficeShapeFill.LinearGradient(0D, OfficeColor.Black, OfficeColor.White);
        shape.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, presentation.SlideSize.Width, presentation.SlideSize.Height).Fill = fill;
        background.SetBackgroundGradient(OfficeColor.Black, OfficeColor.White, 0D);
        foreach (PowerPointSlide slide in new[] { shape, background }) {
            // PowerPoint shows 13, 108, 187 and 236 at these places.
            Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? raster));
            foreach ((double share, int expected) in new[] { (0.05D, 13), (0.25D, 108), (0.5D, 187), (0.75D, 236) })
                Assert.InRange(raster!.GetPixel((int)(raster.Width * share), raster.Height / 2).R, expected - 8, expected + 8);
        }
    }

    [Fact]
    public void ASlantedGradientRunsFromCornerToCornerAlsoInPartsOfAShape() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var fill = OfficeShapeFill.LinearGradient(30D, OfficeColor.Black, OfficeColor.White);
        slide.AddRectangle(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(215)).Fill = fill;
        slide.AddShape(OfficePresetShapeType.Cube, OfficeLength.Points(300), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(215)).Fill = fill;
        Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / presentation.SlideSize.Height.ToPoints();
        // Half of the gradient lies in the middle and its start only in the corner. A gradient cut to the frame is still black further down the side.
        Assert.InRange(raster.GetPixel((int)(120 * scale), (int)(127 * scale)).R, 179, 195);
        Assert.True(raster.GetPixel((int)(24 * scale), (int)(24 * scale)).R < 20);
        Assert.True(raster.GetPixel((int)(24 * scale), (int)(80 * scale)).R is > 20 and < 100);
        Assert.True(raster.GetPixel((int)(490 * scale), (int)(100 * scale)).R > 60);
    }

    [Fact]
    public void TableRowsGrowWithAWordThatIsWiderThanItsCell() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        double slideHeight = presentation.SlideSize.Height.ToPoints(), top = slideHeight - 150D;
        PowerPointTable table = slide.AddTable(2, 1, new PowerPointTableOptions {
            Left = OfficeLength.Points(100), Top = OfficeLength.Points(top), Width = OfficeLength.Points(60), Height = OfficeLength.Points(60)
        });
        table.GetCell(0, 0).Text = "WWWWWWWW";
        table.GetCell(0, 0).Fill = OfficeShapeFill.Solid(OfficeColor.White);
        table.GetCell(1, 0).Text = string.Join("\n", Enumerable.Repeat("x", 9));
        table.GetCell(1, 0).Fill = OfficeShapeFill.Solid(OfficeColor.Red);
        OfficeImageExportResult image = slide.ToImage();
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / slideHeight;
        int x = (int)(157D * scale), y = (int)(top * scale) + 4;
        while (y < raster.Height && raster.GetPixel(x, y) is not { R: > 200, G: < 60 }) y++;

        // The first row holds lines of 21.6 points between its margins, and the second one runs over the edge of the slide.
        double lines = (y / scale - top - 7.2D) / 21.6D;
        Assert.InRange(lines, 1.9D, 5.1D);
        // The line below the header row covers the first point or two of the second row.
        Assert.InRange(lines - Math.Floor(lines), 0D, 0.15D);
        Assert.True(raster.GetPixel(x, raster.Height - 1) is { R: > 200, G: < 60 });
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.PowerpointTextOverflow);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData(1D, false)]
    [InlineData(2D, false)]
    [InlineData(3D, false)]
    [InlineData(null, true)]
    [InlineData(1D, true)]
    [InlineData(2D, true)]
    [InlineData(3D, true)]
    public void GrownTableRowsShowAllLinesOfTheirTextAtEveryScale(double? exportScale, bool styled) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        for (int size = 10; size <= 20; size++) {
            PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions {
                Left = OfficeLength.Points((size - 10) * 60), Top = OfficeLength.Points(100), Width = OfficeLength.Points(58), Height = OfficeLength.Points(10)
            });
            PowerPointTableCell cell = table.GetCell(0, 0);
            cell.Text = "HH\nHH";
            cell.Fill = OfficeShapeFill.Solid(OfficeColor.White);
            foreach (PowerPointTextRun run in cell.Paragraphs.SelectMany(paragraph => paragraph.Runs)) {
                run.FontSize = OfficeLength.Points(size);
                run.Color = OfficeColor.Red;
                run.Underline = styled;
            }
        }
        var options = new PowerPointImageExportOptions();
        if (exportScale.HasValue) options.Scale = exportScale.Value;
        Assert.True(OfficePngReader.TryDecode(slide.ToImage(options).Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / presentation.SlideSize.Height.ToPoints();
        for (int size = 10; size <= 20; size++) {
            Assert.True(Inked(0.3D, 0.9D), $"First line at {size} pt");
            Assert.True(Inked(1.6D, 2.1D), $"Second line at {size} pt");

            bool Inked(double from, double to) {
                for (int y = (int)((103.6D + from * size) * scale); y < (103.6D + to * size) * scale; y++)
                    for (int x = (int)((size - 10) * 60 * scale); x < ((size - 10) * 60 + 50) * scale; x++)
                        if (raster.GetPixel(x, y) is { R: > 150, G: < 130, B: < 130 }) return true;
                return false;
            }
        }
    }

    [Fact]
    public void ATableThatRunsOverTheSlideKeepsItsBordersAndItsWidth() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        double slideHeight = presentation.SlideSize.Height.ToPoints();
        // The nine column widths add up to slightly more than 500 points.
        PowerPointTable table = slide.AddTable(1, 9, new PowerPointTableOptions {
            Left = OfficeLength.Points(100), Top = OfficeLength.Points(slideHeight - 60D), Width = OfficeLength.Points(500), Height = OfficeLength.Points(30)
        });
        table.GetCell(0, 0).Text = string.Join("\n", Enumerable.Repeat("x", 9));
        table.GetCell(0, 0).SetBorders(PowerPointTableCellBorders.All, OfficeColor.Red, OfficeLength.Points(12));
        Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / slideHeight;
        foreach (double x in new[] { 96D, 104D }) Assert.True(raster.GetPixel((int)(x * scale), (int)((slideHeight - 20D) * scale)) is { R: > 200, G: < 60 });
        Assert.True(raster.GetPixel((int)(130D * scale), (int)((slideHeight - 64D) * scale)) is { R: > 200, G: < 60 });
    }

    [Fact]
    public void RowsGrowForTheirOwnTextBeforeTextOverSeveralRows() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTable table = slide.AddTable(3, 2, new PowerPointTableOptions {
            Left = OfficeLength.Points(100), Top = OfficeLength.Points(100), Width = OfficeLength.Points(120), Height = OfficeLength.Points(90)
        });
        table.MergeCells(0, 0, 2, 0);
        table.GetCell(0, 0).Text = string.Join("\n", Enumerable.Repeat("x", 5));
        table.GetCell(1, 1).Text = string.Join("\n", Enumerable.Repeat("x", 3));
        table.GetCell(2, 1).Fill = OfficeShapeFill.Solid(OfficeColor.Red);
        Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / presentation.SlideSize.Height.ToPoints();
        // The middle row takes 72 points for its three lines. The three rows are then high enough for the merged cell.
        Assert.True(raster.GetPixel((int)(215D * scale), (int)(228D * scale)) is { R: > 200, G: < 60 });
        Assert.False(raster.GetPixel((int)(215D * scale), (int)(236D * scale)) is { R: > 200, G: < 60 });
    }

    [Fact]
    public void AMirroredTableStaysInItsPlaceWhenRowsGrow() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTable table = slide.AddTable(2, 1, new PowerPointTableOptions {
            Left = OfficeLength.Points(100), Top = OfficeLength.Points(200), Width = OfficeLength.Points(60), Height = OfficeLength.Points(60)
        });
        table.GetCell(0, 0).Fill = table.GetCell(1, 0).Fill = OfficeShapeFill.Solid(OfficeColor.Red);
        table.GetCell(1, 0).Text = string.Join("\n", Enumerable.Repeat("x", 6));
        table.VerticalFlip = true;
        Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / presentation.SlideSize.Height.ToPoints();
        Assert.False(raster.GetPixel((int)(157D * scale), (int)(190D * scale)) is { R: > 200, G: < 60 });
        Assert.True(raster.GetPixel((int)(157D * scale), (int)(330D * scale)) is { R: > 200, G: < 60 });
    }

    [Fact]
    public void ABeveledPictureUsesTheDecoderOfTheCaller() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        // The header of a Windows metafile without any records that can be drawn.
        var metafile = new byte[108];
        metafile[0] = 1;
        metafile[4] = 108;
        " EMF"u8.CopyTo(metafile.AsSpan(40));
        PowerPointImage picture = slide.AddImageFromStream(new MemoryStream(metafile), OfficeImageFormat.Emf,
            OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(100));
        picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").AppendNew(OfficeXmlNamespaces.DrawingML, "sp3d")
            .AppendNew(OfficeXmlNamespaces.DrawingML, "bevelT").SetAttribute("w", "254000");
        Assert.True(OfficePngReader.TryDecode(slide.ToImage(new PowerPointImageExportOptions { ImageCodec = new RedCodec() }).Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Height / presentation.SlideSize.Height.ToPoints();
        Assert.True(raster.GetPixel((int)(150D * scale), (int)(150D * scale)) is { R: > 200, G: < 60 });
        Assert.NotEqual(raster.GetPixel((int)(150D * scale), (int)(150D * scale)), raster.GetPixel((int)(150D * scale), (int)(198D * scale)));
    }

    private sealed class RedCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(8, 8, OfficeColor.Red);
            return true;
        }
    }

    [Fact]
    public void OutlinedLettersTakeTheFontsOfThePdf() {
        using PowerPointDocument presentation = PowerPointDocument.Load(Fixture);
        foreach (int index in Enumerable.Range(0, presentation.Slides.Count).Where(index => index != 19).Reverse()) presentation.RemoveSlide(index);

        int regular = Export("OfficeIMOBaselineSans-Regular.ttf", out string[] reported);
        Assert.DoesNotContain(reported, message => message.Contains("font of the text", StringComparison.Ordinal));
        Assert.True(regular > 50);
        Assert.NotEqual(regular, Export("OfficeIMOBaselineSans-Bold.ttf", out _));

        // An installed font must not stand in for a character the font lacks, nor a single line for a compound one without a word.
        PowerPointTextRun run = null!;
        foreach (PowerPointTextBox box in presentation.Slides[0].TextBoxes) {
            OfficeXmlNode line = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(OfficeXmlNamespaces.DrawingML, "p")
                .Child(OfficeXmlNamespaces.DrawingML, "r").Child(OfficeXmlNamespaces.DrawingML, "rPr").Child(OfficeXmlNamespaces.DrawingML, "ln");
            if (line.IsNone) continue;
            line.SetAttribute("cmpd", "dbl");
            run = box.Paragraphs[0].Runs[0];
            // A plain paragraph in a font without a file does not take the outline from the others.
            PowerPointTextRun plain = box.AddParagraph("Plain").Runs[0];
            plain.PropertiesElement.Child(OfficeXmlNamespaces.DrawingML, "ln").Remove();
            plain.FontFamily = "Courier New";
        }
        Assert.True(Export("OfficeIMOBaselineSans-Regular.ttf", out reported) > 50);
        Assert.DoesNotContain(reported, message => message.Contains("font of the text", StringComparison.Ordinal));
        Assert.Contains(reported, message => message.Contains("compound outline", StringComparison.Ordinal));
        string text = run.Text;
        run.Text += "\u4E2D";
        Assert.Equal(0, Export("OfficeIMOBaselineSans-Regular.ttf", out reported));
        Assert.Contains(reported, message => message.Contains("font of the text", StringComparison.Ordinal));
        run.Text = text;

        // Without a font to read, installed fonts stay out and the letters keep their text.
        Assert.Equal(0, Export(null, out reported));
        Assert.Contains(reported, message => message.Contains("font of the text", StringComparison.Ordinal));

        // The number of red pixels in the outlined text.
        int Export(string? font, out string[] messages) {
            var configured = new PdfCreateOptions();
            if (font != null) {
                byte[] data = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", font));
                configured.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", data));
            }
            PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
                PdfOptions = configured.With(options => { options.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
            });
            byte[] pdf = result.ToBytes();
            messages = result.Warnings.Select(warning => warning.Message).ToArray();
            Assert.True(OfficePngReader.TryDecode(PdfDocument.Load(new MemoryStream(pdf)).ToImages()[0].Bytes, out OfficeRasterImage? raster));
            double scale = raster!.Width / 960D;
            int red = 0;
            for (int y = (int)(130 * scale); y < 200 * scale; y++)
                for (int x = (int)(505 * scale); x < 685 * scale; x++)
                    if (raster.GetPixel(x, y) is { R: > 170, G: < 60, B: < 60 }) red++;
            return red;
        }
    }

    [Fact]
    public void TheGlowOfAGroupFollowsTheExportedContentAndImageBudget() {
        using PowerPointDocument presentation = PowerPointDocument.Load(Fixture);
        foreach (int index in Enumerable.Range(0, presentation.Slides.Count).Where(index => index != 23).Reverse()) presentation.RemoveSlide(index);
        PowerPointSlide slide = presentation.Slides[0];
        foreach (PowerPointShape shape in slide.Shapes.Where(shape => shape is not PowerPointGroupShape group || !slide.GetGroupChildren(group).OfType<PowerPointImage>().Any()).ToList())
            slide.RemoveShape(shape);
        PowerPointImage picture = slide.GetGroupChildren(Assert.IsType<PowerPointGroupShape>(Assert.Single(slide.Shapes))).OfType<PowerPointImage>().Single();
        byte[] image = picture.ToBytes();

        OfficeRasterImage empty = Render(new PowerPointPdfExportOptions { Content = PowerPointPdfContent.None }, out _);
        Assert.All(empty.GetPixels().Where((_, index) => index % 4 != 3), value => Assert.Equal(255, value));

        // The glow and the content draw the same picture, which is read and counted once.
        Render(new PowerPointPdfExportOptions { MaxTotalEmbeddedImageBytes = image.Length }, out IReadOnlyList<string> once);
        Assert.DoesNotContain("unsupported-picture", once);
        slide.AddImage(new MemoryStream(image), OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(20), OfficeLength.Points(20));
        Render(new PowerPointPdfExportOptions { MaxTotalEmbeddedImageBytes = image.Length }, out IReadOnlyList<string> again);
        Assert.Contains("unsupported-picture", again);

        OfficeRasterImage Render(PowerPointPdfExportOptions options, out IReadOnlyList<string> warnings) {
            options.LossPolicy = OfficeLossPolicy.Report;
            var pdf = new MemoryStream();
            warnings = presentation.SaveAsPdf(pdf, options).Diagnostics.Select(diagnostic => diagnostic.Code).ToList();
            Assert.True(OfficePngReader.TryDecode(PdfDocument.Load(new MemoryStream(pdf.ToArray())).ToImages()[0].Bytes, out OfficeRasterImage? raster));
            return raster!;
        }
    }

    // PowerPoint draws both: a picture stored in the theme as the fill of a shape, and the theme shadow a picture refers to.
    [Fact]
    public void PicturesOfTheThemeAndThemeEffectsOfPicturesAreDrawn() {
        using var package = new MemoryStream();
        using (PowerPointDocument created = PowerPointDocument.Create()) {
            PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(60));
            slide.AddImage(new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Parse("#00B050")))),
                OfficeLength.Points(150), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(60));
            created.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            const string a = "http://schemas.openxmlformats.org/drawingml/2006/main", r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            string media = archive.Entries.Single(entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)).Name;
            string theme = archive.Entries.Single(entry => entry.FullName.StartsWith("ppt/theme/theme", StringComparison.Ordinal)).FullName;
            Edit(archive, theme, root => {
                root.Descendants(XName.Get("fillStyleLst", a)).Single().Elements().First().ReplaceWith(XElement.Parse(
                    $"<a:blipFill xmlns:a='{a}' xmlns:r='{r}'><a:blip r:embed='rId1'/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"));
                root.Descendants(XName.Get("effectStyleLst", a)).Single().Elements().First().ReplaceWith(XElement.Parse(
                    $"<a:effectStyle xmlns:a='{a}'><a:effectLst><a:outerShdw dist='127000' dir='5400000'><a:srgbClr val='C00000'/></a:outerShdw></a:effectLst></a:effectStyle>"));
            });
            using (var writer = new StreamWriter(archive.CreateEntry(theme.Replace("theme/theme", "theme/_rels/theme") + ".rels").Open()))
                writer.Write($"<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='{r}/image' Target='../media/{media}'/></Relationships>");
            Edit(archive, "ppt/slides/slide1.xml", root => {
                foreach (XElement properties in root.Descendants().Where(element => element.Name.LocalName == "spPr").ToList()) {
                    bool picture = properties.Parent!.Name.LocalName == "pic";
                    properties.Elements().Where(element => element.Name.LocalName is not ("xfrm" or "prstGeom")).Remove();
                    properties.Parent.Elements().Where(element => element.Name.LocalName == "style").Remove();
                    properties.AddAfterSelf(new XElement(properties.Name.Namespace + "style", new[] { ("lnRef", 0), ("fillRef", picture ? 0 : 1), ("effectRef", picture ? 1 : 0) }
                        .Select(item => new XElement(XName.Get(item.Item1, a), new XAttribute("idx", item.Item2), new XElement(XName.Get("schemeClr", a), new XAttribute("val", "accent1"))))
                        .Append(new XElement(XName.Get("fontRef", a), new XAttribute("idx", "minor")))));
                }
            });
        }

        package.Position = 0;
        using PowerPointDocument presentation = PowerPointDocument.Load(package);
        PowerPointSlide shown = presentation.Slides[0];
        Assert.True(OfficePngReader.TryDecode(shown.ToImage().Bytes, out OfficeRasterImage? raster));
        double scale = raster!.Width / presentation.SlideSize.Width.ToPoints();
        Assert.Equal(OfficeColor.Parse("#00B050"), raster.GetPixel((int)(60 * scale), (int)(50 * scale)));
        Assert.Equal(OfficeColor.Parse("#C00000"), raster.GetPixel((int)(190 * scale), (int)(85 * scale)));

        static void Edit(ZipArchive archive, string name, Action<XElement> change) {
            ZipArchiveEntry entry = archive.GetEntry(name)!;
            XElement root;
            using (Stream stream = entry.Open()) root = XElement.Load(stream);
            change(root);
            entry.Delete();
            using Stream target = archive.CreateEntry(name).Open();
            root.Save(target);
        }
    }

    private static void AssertColour(byte[] png, int x, int y, string expected) {
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        double scale = raster!.Width / 960D;
        OfficeColor actual = raster.GetPixel((int)(x * scale), (int)(y * scale)), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }
}
