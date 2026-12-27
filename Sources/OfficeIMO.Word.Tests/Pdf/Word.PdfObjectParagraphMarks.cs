using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("image", 24D)]
    [InlineData("shape", 36D)]
    [InlineData("group", 36D)]
    [InlineData("hidden-shape", 36D)]
    public void SaveAsPdf_ObjectOnlyParagraphDoesNotAddAnotherEmptyLine(string kind, double objectHeight) {
        double baseline = ObjectMarkGap("none", false);
        double actual = ObjectMarkGap(kind, false);
        Assert.Equal(objectHeight, actual - baseline, 3);
        double withBlank = ObjectMarkGap(kind, true);
        Assert.Equal(baseline, withBlank - actual, 3);
    }

    // The space after a shape at the end of a page ends there, so the next paragraph starts at the top of its page.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_SpaceAfterAShapeAtThePageEndIsNotContinuedOnTheNextPage(bool group) {
        Assert.Equal(NextPageBaseline(0D), NextPageBaseline(20D), 3);

        double NextPageBaseline(double after) {
            using WordDocument document = WordDocument.Create();
            SetObjectMarkNormalStyle(document);
            // The text area is 648 points high.
            WordPartXml.EditSectionProperties(document.Sections[0], properties => {
                properties.RemoveAllChildren<W.PageSize>();
                properties.RemoveAllChildren<W.PageMargin>();
                properties.Append(new W.PageSize { Width = 12240U, Height = 15840U }, new W.PageMargin { Top = 1440, Bottom = 1440, Left = 1440U, Right = 1440U, Header = 720U, Footer = 720U, Gutter = 0U });
            });
            document.AddParagraph("A").Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).SpacingBetweenLines = new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "11860", LineRule = W.LineSpacingRuleValues.Exact });
            WordParagraph shape = document.AddParagraph();
            shape.SpacingAfter = OfficeLength.Points(after);
            if (group) shape.AddShapeGroup(new[] { new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(50)),
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(50)) });
            else WordShape.AddDrawingShape(shape, OfficePresetShapeType.Rectangle, OfficeLength.Points(48), OfficeLength.Points(50));
            document.AddParagraph("B");
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            Assert.Equal(2, pdf.NumberOfPages);
            return pdf.GetPage(2).Letters.Single(letter => letter.Value == "B").StartBaseLine.Y;
        }
    }

    [Fact]
    public void SaveAsPdf_ObjectWithoutFlowHeightStillRetainsItsVisibleParagraphMark() {
        double baseline = ObjectMarkGap("none", false);
        Assert.Equal(baseline * 2D, ObjectMarkGap("anchored-image", false), 3);
    }

    [Theory]
    [InlineData("image", false)]
    [InlineData("image", true)]
    [InlineData("shape", false)]
    [InlineData("shape", true)]
    [InlineData("group", false)]
    [InlineData("group", true)]
    public void SaveAsPdf_ObjectParagraphRetainsDirectAndInheritedSpacingAndCollapsesNeighbors(string kind, bool inherited) {
        double baseline = ObjectMarkGap(kind, false);
        Assert.Equal(40D, ObjectMarkGap(kind, false, inherited, spaced: true) - baseline, 3);
        Assert.Equal(60D, ObjectMarkGap(kind, false, inherited, spaced: true, neighborSpacing: 30D) - baseline, 3);
    }

    [Theory]
    [InlineData("image", false)]
    [InlineData("image", true)]
    [InlineData("shape", false)]
    [InlineData("shape", true)]
    [InlineData("group", false)]
    [InlineData("group", true)]
    public void SaveAsPdf_ObjectParagraphHonorsDirectAndInheritedMinimumLineHeight(string kind, bool inherited) {
        Assert.Equal(80D, ObjectMarkGap(kind, false, inherited, minimumHeight: 80D) - ObjectMarkGap("none", false), 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_MixedFlowAndAnchoredImagesUseOneParagraphFrame(bool spaced) {
        Assert.Equal(ObjectMarkGap("image", false, spaced: spaced),
            ObjectMarkGap("image", false, spaced: spaced, mixedAnchor: true), 3);
    }

    [Theory]
    [InlineData("image", true)]
    [InlineData("image", false)]
    [InlineData("shape", true)]
    [InlineData("shape", false)]
    [InlineData("group", true)]
    [InlineData("group", false)]
    public void SaveAsPdf_ObjectParagraphCollapsesSpacingWithVisibleBlankNeighbors(string kind, bool blankBefore) {
        double baseline = ObjectMarkGap(kind, false, spaced: true, neighborSpacing: 30D);
        double actual = ObjectMarkGap(kind, !blankBefore, spaced: true, neighborSpacing: 30D, spacedBlank: true, blankBefore: blankBefore);
        Assert.Equal(ObjectMarkGap("none", false) + 20D, actual - baseline, 3);
    }

    [Theory]
    [InlineData("image-short")]
    [InlineData("shape-short")]
    [InlineData("group-short")]
    public void SaveAsPdf_ShortObjectRetainsItsNaturalParagraphMarkMinimum(string kind) {
        double markHeight = ObjectMarkGap("none", false);
        Assert.Equal(markHeight * 2D, ObjectMarkGap(kind, false), 3);
    }

    [Theory]
    [InlineData("shape", true)]
    [InlineData("shape-short", true)]
    [InlineData("shape-inline", false)]
    [InlineData("shape-inline-short", false)]
    public void SaveAsPdf_MinimumLineHeightRetainsShapeLineAlignment(string kind, bool lineTop) {
        double normalTop = 0D, minimumTop = 0D;
        double normalGap = ObjectMarkGap(kind, false, inspect: page => normalTop = ShapeTop(page));
        ObjectMarkGap(kind, false, minimumHeight: 80D, inspect: page => minimumTop = ShapeTop(page));
        double expectedShift = lineTop ? 0D : 80D - (normalGap - ObjectMarkGap("none", false));
        Assert.Equal(expectedShift, normalTop - minimumTop, 3);

        static double ShapeTop(UglyToad.PdfPig.Content.Page page) =>
            Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value.Top;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_OversizedBodyPictureRetainsAuthoredFrameAboveMinimumLineHeightInPageAndColumn(bool columns) {
        byte[] bytes = ObjectBoundaryPdf(columns, wide: true);
        using var pdf = PdfPigDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        double gap = Assert.Single(page.Letters, l => l.Value == "A").StartBaseLine.Y -
            Assert.Single(page.Letters, l => l.Value == "B").StartBaseLine.Y;
        // The authored 1000 x 100 pt frame exceeds the 80 pt minimum. Word
        // retains its dimensions across body/column admission and clips paint
        // at the physical page rather than shrinking the picture to the text box.
        Assert.Equal(100D, gap - ObjectMarkGap("none", false), 3);
        var image = Assert.Single(page.GetImages());
        Assert.Equal(100D, image.BoundingBox.Height, 3);
        Assert.Equal(1000D, image.BoundingBox.Width, 3);
        Assert.Equal(Assert.Single(page.Letters, l => l.Value == "A").StartBaseLine.X, image.BoundingBox.Left, 3);
        Assert.True(image.BoundingBox.Right > page.Width);

        PdfPageRenderResult rendered = Assert.Single(PdfDocument.Load(bytes).Render.Pages(
            options: new PdfImageExportOptions { Scale = 72 / 96D }));
        Assert.True(rendered.Succeeded, string.Join("\n", rendered.Diagnostics));
        Assert.True(OfficeRasterImageDecoder.TryDecode(rendered.Bytes!, out OfficeRasterImage? bitmap));
        Assert.Equal((int)Math.Ceiling(page.Width), bitmap!.Width);
        int pictureMiddle = (int)Math.Floor(page.Height - (image.BoundingBox.Top + image.BoundingBox.Bottom) / 2D);
        OfficeColor edge = bitmap.GetPixel(bitmap.Width - 2, pictureMiddle);
        Assert.InRange(Math.Abs(edge.R - OfficeColor.Green.R), 0, 8);
        Assert.InRange(Math.Abs(edge.G - OfficeColor.Green.G), 0, 8);
        Assert.InRange(Math.Abs(edge.B - OfficeColor.Green.B), 0, 8);
    }

    [Fact]
    public void SaveAsPdf_ExtremeHiddenShapeInColumnsFailsWithoutUnboundedPagination() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.RemoveAllChildren<W.Columns>();
            section.Append(new W.Columns { ColumnCount = 2, EqualWidth = true, Space = "720" });
        });
        WordShape shape = document.AddParagraph().AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(48), OfficeLength.Points(36), new WordShapeOptions { FillColor = OfficeColor.Parse("#00A060"), Vml = true });
        shape.Hidden = true;
        shape.Height = OfficeLength.Emus(long.MaxValue);

        var error = Assert.Throws<OfficeConversionException>(() => document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes());
        Assert.IsType<ArgumentException>(error.InnerException);
        Assert.Contains("cannot fit", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ObjectKeptTogetherAlsoStaysWithFollowingText(bool columns) {
        using var pdf = PdfPigDocument.Open(ObjectBoundaryPdf(columns, wide: false));
        var page = pdf.GetPage(pdf.NumberOfPages);
        var image = Assert.Single(page.GetImages());
        var caption = Assert.Single(page.Letters, l => l.Value == "B");
        Assert.Equal(caption.StartBaseLine.X, image.BoundingBox.Left, 3);
        if (columns) {
            Assert.Equal(1, pdf.NumberOfPages);
            Assert.True(image.BoundingBox.Left > 300D);
        } else {
            Assert.Equal(2, pdf.NumberOfPages);
            Assert.Empty(pdf.GetPage(1).GetImages());
        }
    }

    private static byte[] ObjectBoundaryPdf(bool columns, bool wide) {
        using WordDocument document = WordDocument.Create();
        SetObjectMarkNormalStyle(document);
        if (columns) {
            WordPartXml.EditSectionProperties(document.Sections[0], section => {
                section.RemoveAllChildren<W.Columns>();
                section.Append(new W.Columns { ColumnCount = 2, EqualWidth = true, Space = "720" });
            });
        }
        var first = document.AddParagraph("A");
        if (!wide) first.SpacingAfter = global::OfficeIMO.OfficeLength.Points(610D);
        var p = document.AddParagraph();
        p.Edit(xml => xml.ParagraphProperties = wide
            ? new W.ParagraphProperties(new W.SpacingBetweenLines { Line = "1600", LineRule = W.LineSpacingRuleValues.AtLeast })
            : new W.ParagraphProperties(new W.KeepNext()));
        using var image = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(64, 32, OfficeColor.Green), OfficeImageExportFormat.Png));
        p.AddImage(image, OfficeIMO.OfficeLength.Pixels(wide ? 1000D * 96D / 72D : 64D), OfficeIMO.OfficeLength.Pixels(wide ? 100D * 96D / 72D : 32D), new OfficeIMO.Word.WordImageOptions { FileName = "boundary.png" });
        document.AddParagraph("B");
        return document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
    }

    private static double ObjectMarkGap(string kind, bool followingBlank, bool inherited = false, bool spaced = false,
        double neighborSpacing = 0D, double minimumHeight = 0D, bool mixedAnchor = false, bool spacedBlank = false, bool blankBefore = false,
        Action<UglyToad.PdfPig.Content.Page>? inspect = null) {
        using WordDocument document = WordDocument.Create();
        SetObjectMarkNormalStyle(document);
        document.AddParagraph("A").SpacingAfter = global::OfficeIMO.OfficeLength.Points(neighborSpacing);
        if (kind != "none") {
            void AddBlank() {
                WordParagraph blank = document.AddParagraph();
                if (spacedBlank) { blank.SpacingBefore = global::OfficeIMO.OfficeLength.Points(20D); blank.SpacingAfter = global::OfficeIMO.OfficeLength.Points(20D); }
            }
            if (blankBefore) AddBlank();
            WordParagraph p = document.AddParagraph();
            if (spaced) {
                if (inherited) {
                    WordPartXml.EditStyles(document, styles => styles.Append(new W.Style {
                        StyleId = "ObjectSpacing", Type = W.StyleValues.Paragraph, CustomStyle = true,
                        StyleName = new W.StyleName { Val = "Object Spacing" }, BasedOn = new W.BasedOn { Val = "Normal" },
                        StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines { Before = "400", After = "400" })
                    }));
                    p.StyleId("ObjectSpacing");
                } else {
                    p.SpacingBefore = global::OfficeIMO.OfficeLength.Points(20D);
                    p.SpacingAfter = global::OfficeIMO.OfficeLength.Points(20D);
                }
            }
            if (minimumHeight > 0D) {
                var spacing = new W.SpacingBetweenLines { Line = (minimumHeight * 20D).ToString(System.Globalization.CultureInfo.InvariantCulture), LineRule = W.LineSpacingRuleValues.AtLeast };
                if (inherited) {
                    WordPartXml.EditStyles(document, styles => styles.Append(new W.Style {
                        StyleId = "ObjectMinimum", Type = W.StyleValues.Paragraph, CustomStyle = true,
                        StyleName = new W.StyleName { Val = "Object Minimum" }, BasedOn = new W.BasedOn { Val = "Normal" },
                        StyleParagraphProperties = new W.StyleParagraphProperties(spacing)
                    }));
                    p.StyleId("ObjectMinimum");
                } else {
                    p.Edit(xml => {
                        xml.ParagraphProperties ??= new W.ParagraphProperties();
                        xml.ParagraphProperties.SpacingBetweenLines = spacing;
                    });
                }
            }
            if (kind.StartsWith("group", StringComparison.Ordinal)) {
                p.AddShapeGroup(new[] {
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(kind.EndsWith("short", StringComparison.Ordinal) ? 6 : 36)) { FillColor = OfficeColor.Parse("00A060") },
                    new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(kind.EndsWith("short", StringComparison.Ordinal) ? 6 : 36)) { FillColor = OfficeColor.Parse("00A060") }
                });
            } else if (kind.StartsWith("shape-inline", StringComparison.Ordinal)) {
                WordShape shape = WordShape.AddDrawingShape(p, OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(48), OfficeIMO.OfficeLength.Points(kind.EndsWith("short", StringComparison.Ordinal) ? 6 : 36));
                shape.FillColor = OfficeColor.Parse("00A060");
            } else if (kind.StartsWith("shape", StringComparison.Ordinal) || kind == "hidden-shape") {
                WordShape shape = p.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(48), OfficeIMO.OfficeLength.Points(kind.EndsWith("short", StringComparison.Ordinal) ? 6 : 36), new WordShapeOptions { FillColor = OfficeIMO.OfficeColor.Parse("#00A060"), Vml = true });
                if (kind == "hidden-shape") shape.Hidden = true;
            } else {
                using var image = new MemoryStream(OfficeRasterImageEncoder.Encode(
                    new OfficeRasterImage(64, 32, OfficeColor.Green), OfficeImageExportFormat.Png));
                WordImage inserted = p.AddImage(image, OfficeIMO.OfficeLength.Pixels(64), OfficeIMO.OfficeLength.Pixels(kind == "image-short" ? 8 : 32), new OfficeIMO.Word.WordImageOptions { FileName = "mark.png", Wrapping = kind == "anchored-image" ? WordTextWrapping.InFrontOfText : WordTextWrapping.InLineWithText });
                if (kind == "anchored-image") {
                    inserted.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                    inserted.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                    inserted.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(140 * 12700);
                    inserted.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(160 * 12700);
                }
                if (mixedAnchor) {
                    image.Position = 0;
                    WordImage anchored = p.AddImage(image, OfficeIMO.OfficeLength.Pixels(64), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "anchor.png", Wrapping = WordTextWrapping.InFrontOfText });
                    anchored.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                    anchored.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                    anchored.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(140 * 12700);
                    anchored.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(160 * 12700);
                }
            }
            if (followingBlank) AddBlank();
        }
        document.AddParagraph("B").SpacingBefore = global::OfficeIMO.OfficeLength.Points(neighborSpacing);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        inspect?.Invoke(pdf.GetPage(1));
        if (mixedAnchor) Assert.Equal(2, pdf.GetPage(1).GetImages().Count());
        return Assert.Single(letters, l => l.Value == "A").StartBaseLine.Y -
            Assert.Single(letters, l => l.Value == "B").StartBaseLine.Y;
    }

    private static void SetObjectMarkNormalStyle(WordDocument document) {
        WordPartXml.EditStyles(document, styles => {
            W.Style normal = styles.Elements<W.Style>().Single(s => s.StyleId?.Value == "Normal");
            normal.StyleRunProperties = new W.StyleRunProperties(
                new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial", EastAsia = "Arial", ComplexScript = "Arial" },
                new W.FontSize { Val = "24" }, new W.FontSizeComplexScript { Val = "24" });
            normal.StyleParagraphProperties = new W.StyleParagraphProperties(new W.SpacingBetweenLines {
                Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto
            });
        });
    }
}
