using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Wpg = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class PdfShapeGroupTests {
    [Theory]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public void BehindTextGroupsFollowMirroredMarginsAndRetainPageRelativePositions(bool marginRelative, int startNumber) {
        using WordDocument word = WordDocument.Create();
        var section = word.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(300D); section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(300D);
        section.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(40D); section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(70D);
        section.PageSetup.Margins.Top = section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(40D);
        section.AddPageNumbering(startNumber);
        word.Settings.MirrorMargins = true;
        word.AddParagraph("First");
        var paragraph = word.AddParagraph("Second");
        paragraph.PageBreakBeforeOverride = true;
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(8), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("0000FF") }
        }, OfficeLength.Points(10), OfficeLength.Points(60));
        paragraph.EditRun(run => {
            var anchor = run.Descendants<DW.Anchor>().Single();
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DW.WrapSquare>();
            anchor.AddChild(new DW.WrapNone(), true);
            anchor.HorizontalPosition!.RelativeFrom = marginRelative ? DW.HorizontalRelativePositionValues.Margin : DW.HorizontalRelativePositionValues.Page;
            anchor.VerticalPosition!.RelativeFrom = DW.VerticalRelativePositionValues.Page;
        });

        var result = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        Assert.Equal(2, pdf.Reader.Pages().Count);
        double x = marginRelative ? (startNumber == 1 ? 70 : 40) + 10 : 10;
        var bitmap = Render(pdf, 2);
        AssertPixel(bitmap, (int)x + 6, 66, 255, 0, 0);
        AssertPixel(bitmap, (int)x + 28, 66, 0, 0, 255);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.StartsWith("native-shape-group-"));
    }

    [Fact]
    public void PageAnchoredGroupStartingLeftOfThePageDrawsItsVisiblePart() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph("Body");
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(60), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(60), OfficeLength.Points(0), OfficeLength.Points(20), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("0000FF") }
        }, OfficeLength.Points(10), OfficeLength.Points(60));
        paragraph.EditRun(run => {
            var anchor = run.Descendants<DW.Anchor>().Single();
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DW.WrapSquare>();
            anchor.AddChild(new DW.WrapNone(), true);
            anchor.HorizontalPosition!.RelativeFrom = DW.HorizontalRelativePositionValues.Page;
            anchor.HorizontalPosition.PositionOffset = new DW.PositionOffset("-254000");
            anchor.VerticalPosition!.RelativeFrom = DW.VerticalRelativePositionValues.Page;
        });

        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        var bitmap = Render(pdf, 1);
        // The group starts 20pt left of the page, so its red child shows from 0 to 40 and the blue one from 40 to 60.
        AssertPixel(bitmap, 20, 66, 255, 0, 0);
        AssertPixel(bitmap, 50, 66, 0, 0, 255);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.StartsWith("native-shape-group-"));
    }

    // Public reporter fixture: https://github.com/EvotecIT/OfficeIMO/issues/2675
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReporterGroupedDrawingConvertsAsOnePageWithoutChangingSource(bool legacyOnly) {
        using WordDocument word = WordDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "Drawing", "WordGroupedWarning.docx"));
        if (legacyOnly) {
            word.Paragraphs[0].Edit(p => {
                var alternate = p.Descendants<AlternateContent>().Single();
                alternate.GetFirstChild<AlternateContentChoice>()!.Requires = "unknownDrawing";
                alternate.AddNamespaceDeclaration("unknownDrawing", "urn:unsupported-drawing");
            });
        }
        var paragraph = Assert.Single(word.Paragraphs);
        Assert.False(paragraph.IsShape);
        if (!legacyOnly) {
            Assert.True(paragraph.IsShapeGroup);
            Assert.Equal(6, paragraph.ShapeGroup!.ChildCount);
            Assert.True(paragraph.ShapeGroup.TryGetLayoutSnapshot(out var layout));
            Assert.Equal(217D, layout!.WidthPoints, 6);
        }
        string before = WordPartXml.Document(word).OuterXml;
        using var output = new MemoryStream();
        var result = word.ConvertToPdfWithEvidence().Save(output);
        Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
        Assert.Equal(before, WordPartXml.Document(word).OuterXml);
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(output.ToArray()));
        Assert.Single(pdf.Reader.Pages());
        var bitmap = Render(pdf, 1);
        AssertPixel(bitmap, 90, 80, 255, 0, 0); // panel, in page points
        AssertPixel(bitmap, 95, 102, 255, 255, 255); // white warning triangle
        AssertPixel(bitmap, 103, 100, 0, 0, 0); // exclamation mark
        AssertPixel(bitmap, 300, 80, 255, 255, 255); // outside the 217-point group
        Assert.DoesNotContain(result.ConversionDiagnostics, item => item.Code == "native-shape-group-unsupported");
        Assert.DoesNotContain(result.ConversionDiagnostics, item => item.Code == "native-shape-group-vml-fallback");
        SaveEvidence(pdf, legacyOnly ? "reporter-vml" : "reporter-drawingml");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeGroupScalesNestedCoordinatesAndKeepsAllChildren(bool alternateContent) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(18)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(54), OfficeLength.Points(18), OfficeLength.Points(36), OfficeLength.Points(18)) { FillColor = OfficeColor.Parse("0000FF") }
        });
        paragraph.EditRun(run => {
            var drawing = run.GetFirstChild<W.Drawing>()!;
            var group = drawing.Descendants<Wpg.WordprocessingGroup>().Single();
            var transform = group.GetFirstChild<Wpg.GroupShapeProperties>()!.GetFirstChild<A.TransformGroup>()!;
            transform.ChildOffset = new A.ChildOffset { X = 100, Y = 200 };
            foreach (var child in group.Elements<Wps.WordprocessingShape>()) {
                var t = child.GetFirstChild<Wps.ShapeProperties>()!.GetFirstChild<A.Transform2D>()!;
                t.Offset!.X = t.Offset.X!.Value + 100;
                t.Offset.Y = t.Offset.Y!.Value + 200;
            }
            var nestedTransform = (A.TransformGroup)transform.CloneNode(true);
            nestedTransform.Offset = new A.Offset { X = 100, Y = 200 };
            var first = group.Elements<Wps.WordprocessingShape>().First();
            first.Remove();
            group.Append(new Wpg.GroupShape(new Wpg.GroupShapeProperties(nestedTransform), first));
            drawing.Inline!.Extent!.Cx = 180 * 12700L;
            drawing.Inline.Extent.Cy = 72 * 12700L;
            if (alternateContent) WrapInAlternateContent(run, drawing, "wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
        });
        Assert.True(paragraph.IsShapeGroup);
        Assert.False(paragraph.IsShape);
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        Assert.Single(pdf.Reader.Pages());
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.StartsWith("native-shape-group-"));
        var bitmap = Render(pdf, 1);
        AssertPixel(bitmap, 80, 80, 255, 0, 0);
        AssertPixel(bitmap, 190, 115, 0, 0, 255);
        SaveEvidence(pdf, "native-scaled-" + alternateContent);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ParagraphRelativeGroupFollowsAnchorAfterPaginationAndCoexistsWithImage(bool columns, bool heading) {
        using WordDocument word = WordDocument.Create();
        word.Sections[0].PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(300D);
        word.Sections[0].PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(300D);
        if (columns) { word.Sections[0].ColumnCount = 2; word.Sections[0].ColumnsSpace = global::OfficeIMO.OfficeLength.Points(6); }
        for (int i = 0; i < (columns ? 40 : 20); i++) word.AddParagraph("Filler " + i).FontSize = global::OfficeIMO.OfficeLength.Points(12);
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(12), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("00FF00") }
        }, OfficeLength.Points(10), OfficeLength.Points(0));
        paragraph.EditRun(run => {
            var anchor = run.Descendants<DW.Anchor>().Single();
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DW.WrapSquare>();
            anchor.Append(new DW.WrapNone());
            anchor.VerticalPosition!.RelativeFrom = DW.VerticalRelativePositionValues.Paragraph;
        });
        paragraph.AddText("ANCHOR");
        if (heading) paragraph.Style(WordParagraphStyle.Heading1);
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new W.ParagraphProperties();
            p.ParagraphProperties.KeepLines = new W.KeepLines();
        });
        using var imageStream = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Blue), OfficeImageExportFormat.Png));
        var image = paragraph.AddText(string.Empty).AddImage(imageStream, OfficeIMO.OfficeLength.Pixels(8), OfficeIMO.OfficeLength.Pixels(8), new OfficeIMO.Word.WordImageOptions { FileName = "fixed.png", Wrapping = WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(40 * 12700);
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700);
        var result = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)) });
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        var page = Assert.Single(pdf.Reader.Pages(), item => pdf.Reader.Text(OfficePageSelector.From(item.PageNumber)).Contains("ANCHOR"));
        Assert.True(page.PageNumber > 1);
        Assert.Equal(page.PageNumber, Assert.Single(pdf.Images.GetPlacements()).PageNumber);
        var bitmap = Render(pdf, page.PageNumber);
        // The group starts at the final paragraph top, rather than at the page top.
        AssertPixel(bitmap, 15, 5, 255, 255, 255);
        byte[] pixels = bitmap.GetPixels();
        int redRow = Enumerable.Range(0, bitmap.Height).First(row => pixels[(row * bitmap.Width + 15) * 4] > 240 && pixels[(row * bitmap.Width + 15) * 4 + 1] < 20);
        Assert.True(redRow >= 30);
        var span = Assert.Single(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes())).Pages[page.PageNumber - 1].GetTextSpans(), item => item.Text.Contains("ANCHOR"));
        Assert.InRange(300D - span.Y - redRow, 0D, span.FontSize + 5D);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.StartsWith("native-shape-group-"));
        SaveEvidence(pdf, "paragraph-group-" + columns + "-heading-" + heading);
    }

    [Fact]
    public void NativeShapeUsesSelectedDrawingInsteadOfInactiveVmlFallback() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        paragraph.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(18)).FillColor = OfficeColor.Parse("FF0000");
        paragraph.EditRun(run => {
            var drawing = run.GetFirstChild<W.Drawing>()!;
            var alternate = WrapInAlternateContent(run, drawing, "wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
            alternate.GetFirstChild<AlternateContentFallback>()!.Append(new W.Picture(new V.Rectangle {
                Style = "width:4320pt;height:900pt", FillColor = "blue"
            }));
        });
        Assert.Equal(OfficeColor.Parse("FF0000"), paragraph.Shape!.FillColor);
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(word.ToPdf().ToBytes()));
        AssertPixel(Render(pdf, 1), 80, 80, 255, 0, 0);
    }

    [Fact]
    public void UnsupportedGroupGeometryReportsLossInsteadOfRenderingAnInventedRectangle() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph("Visible text");
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(18)),
            new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(36), OfficeLength.Points(0), OfficeLength.Points(18), OfficeLength.Points(18))
        });
        paragraph.EditRun(run => {
            var properties = run.Descendants<Wps.ShapeProperties>().First();
            properties.RemoveAllChildren<A.PresetGeometry>();
            properties.Append(new A.CustomGeometry());
        });
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        Assert.Contains("Visible text", pdf.Reader.Text());
        Assert.Contains(result.Warnings, item => item.Code == "native-shape-group-unsupported");
    }

    [Fact]
    public void WrappingGroupStaysAtItsAnchorAndKeepsTextBesideIt() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph().AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(90)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(54), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(90)) { FillColor = OfficeColor.Parse("0000FF") }
        }, OfficeLength.Points(72), OfficeLength.Points(80));
        word.AddParagraph("Beside");
        var result = word.ConvertToPdfWithEvidence();
        byte[] bytes = result.Value.ToBytes();
        OfficeRasterImage page = Render(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(bytes)), 1);
        AssertPixel(page, 90, 120, 255, 0, 0);
        AssertPixel(page, 144, 120, 0, 0, 255);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var text = Assert.Single(pdf.GetPage(1).GetWords()).BoundingBox;
        Assert.InRange(text.Left, 162D, 180D);
        Assert.InRange(pdf.GetPage(1).Height - text.Top, 80D, 170D);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.StartsWith("native-shape-group-"));
    }

    // A group placed in line with text takes its place in the line, pictures and turned children included.
    [Fact]
    public void InlineGroupSitsInItsLineWithPicturesAndTurnedChildren() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph("BEFORE");
        WordParagraph holder = paragraph.AddText(string.Empty);
        holder.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(20), OfficeLength.Points(40)) { FillColor = OfficeColor.Parse("0000FF") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(40), OfficeLength.Points(15), OfficeLength.Points(40), OfficeLength.Points(10)) { FillColor = OfficeColor.Parse("008000") }
        });
        paragraph.AddText("AFTER");
        W.Drawing donor = DetachPictureDrawing(word, OfficeColor.Red);
        holder.EditRun(xml => {
            var group = xml.Descendants<Wpg.WordprocessingGroup>().Single();
            var shapes = group.Elements<Wps.WordprocessingShape>().ToList();
            // The bar turned upright covers the middle of the group's full height.
            shapes[1].GetFirstChild<Wps.ShapeProperties>()!.Transform2D!.Rotation = 5400000;
            var picture = (DocumentFormat.OpenXml.Drawing.Pictures.Picture)donor.Descendants<DocumentFormat.OpenXml.Drawing.Pictures.Picture>().Single().CloneNode(true);
            picture.ShapeProperties!.Transform2D = (A.Transform2D)shapes[0].GetFirstChild<Wps.ShapeProperties>()!.Transform2D!.CloneNode(true);
            group.ReplaceChild(picture, shapes[0]);
        });

        using var output = new MemoryStream();
        var result = word.ConvertToPdfWithEvidence().Save(output);
        Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
        byte[] bytes = output.ToArray();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var before = words.Single(item => item.Text == "BEFORE").BoundingBox;
        var after = words.Single(item => item.Text == "AFTER").BoundingBox;
        Assert.Equal(before.Bottom, after.Bottom, 1);
        Assert.Equal(80D, after.Left - before.Right, 0);
        OfficeRasterImage page = Render(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(bytes)), 1);
        int left = (int)before.Right, bottom = (int)(pdf.GetPage(1).Height - before.Bottom);
        AssertPixel(page, left + 10, bottom - 20, 255, 0, 0);
        AssertPixel(page, left + 60, bottom - 36, 0, 128, 0);
        AssertPixel(page, left + 45, bottom - 20, 255, 255, 255);
    }

    // Both the pictures of a group in a line of text and those of a group on its own count against the paragraph's limit.
    [Theory]
    [InlineData("BEFORE")]
    [InlineData("")]
    public void GroupPicturesCountAgainstTheParagraphImageLimit(string text) {
        using WordDocument word = WordDocument.Create();
        WordParagraph holder = word.AddParagraph(text).AddText(string.Empty);
        holder.AddShapeGroup(new[] { 0D, 40D }.Select(left => new WordShapeGroupItem(OfficePresetShapeType.Rectangle,
            OfficeLength.Points(left), OfficeLength.Points(0), OfficeLength.Points(20), OfficeLength.Points(20))).ToArray());
        W.Drawing donor = DetachPictureDrawing(word, OfficeColor.Red);
        holder.EditRun(xml => {
            var group = xml.Descendants<Wpg.WordprocessingGroup>().Single();
            foreach (Wps.WordprocessingShape shape in group.Elements<Wps.WordprocessingShape>().ToList()) {
                var picture = (DocumentFormat.OpenXml.Drawing.Pictures.Picture)donor.Descendants<DocumentFormat.OpenXml.Drawing.Pictures.Picture>().Single().CloneNode(true);
                picture.ShapeProperties!.Transform2D = (A.Transform2D)shape.GetFirstChild<Wps.ShapeProperties>()!.Transform2D!.CloneNode(true);
                group.ReplaceChild(picture, shape);
            }
        });

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => word.ConvertToPdfWithEvidence(new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
        Assert.Null(Record.Exception(() => word.ConvertToPdfWithEvidence(new WordPdfExportOptions { MaxImagesPerParagraph = 2 })));
    }

    // A group wider than the text runs past the margin at its own size.
    [Fact]
    public void InlineGroupWiderThanTheTextKeepsItsSize() {
        using WordDocument word = WordDocument.Create();
        word.Sections[0].PageSetup.Size.Width = OfficeLength.Points(300D);
        word.Sections[0].PageSetup.Margins.Left = word.Sections[0].PageSetup.Margins.Right = OfficeLength.Points(50D);
        word.AddParagraph().AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(120), OfficeLength.Points(40)) { FillColor = OfficeColor.Red },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(120), OfficeLength.Points(0), OfficeLength.Points(110), OfficeLength.Points(40)) { FillColor = OfficeColor.Blue }
        });
        word.AddParagraph("AFTER");
        byte[] bytes = word.ToPdf().ToBytes();
        OfficeRasterImage page = Render(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(bytes)), 1);
        AssertPixel(page, 165, 90, 255, 0, 0);
        AssertPixel(page, 275, 90, 0, 0, 255);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.InRange(pdf.GetPage(1).Height - Assert.Single(pdf.GetPage(1).GetWords()).BoundingBox.Top, 112D, 145D);
    }

    // A shape that stores its own outline is drawn with it, not as its bounding rectangle.
    [Fact]
    public void ShapeDrawsItsStoredOutline() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(80), OfficeLength.Points(80)) { FillColor = OfficeColor.Red },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(90), OfficeLength.Points(0), OfficeLength.Points(10), OfficeLength.Points(80)) { FillColor = OfficeColor.Blue }
        }, OfficeLength.Points(100), OfficeLength.Points(100));
        paragraph.EditRun(run => {
            var properties = run.Descendants<Wps.ShapeProperties>().First();
            // A triangle with its right angle at the bottom left, in a coordinate space of its own.
            properties.ReplaceChild(new A.CustomGeometry(new A.AdjustValueList(), new A.PathList(new A.Path(
                new A.MoveTo(new A.Point { X = "0", Y = "0" }), new A.LineTo(new A.Point { X = "200", Y = "100" }),
                new A.LineTo(new A.Point { X = "0", Y = "100" }), new A.CloseShapePath()) { Width = 200L, Height = 100L })),
                properties.GetFirstChild<A.PresetGeometry>()!);
        });
        OfficeRasterImage page = Render(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(word.ToPdf().ToBytes())), 1);
        AssertPixel(page, 115, 165, 255, 0, 0);
        AssertPixel(page, 165, 115, 255, 255, 255);
    }

    [Fact]
    public void ExplicitNoFillKeepsAnOverlappingGroupChildTransparent() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(18)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(36), OfficeLength.Points(18)) { StrokeColor = OfficeColor.Parse("0000FF") }
        });
        paragraph.EditRun(run => {
            var properties = run.Descendants<Wps.ShapeProperties>().Last();
            properties.RemoveAllChildren<A.SolidFill>();
            properties.InsertAt(new A.NoFill(), 2);
        });
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(word.ToPdf().ToBytes()));
        AssertPixel(Render(pdf, 1), 80, 80, 255, 0, 0);
    }

    [Fact]
    public void BehindTextGroupDoesNotCoverEarlierParagraphsAndRespectsGroupZOrder() {
        using WordDocument word = WordDocument.Create();
        WordParagraph first = word.AddParagraph("FIRST TEXT");
        first.FontSize = OfficeLength.Points(18);
        first.Color = OfficeColor.Black;
        foreach (var item in new[] { (Color: "00FF00", Z: 20U), (Color: "FF0000", Z: 10U) }) {
            var paragraph = word.AddParagraph("Anchor");
            paragraph.AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(140), OfficeLength.Points(36)) { FillColor = OfficeColor.Parse(item.Color) },
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(140), OfficeLength.Points(0), OfficeLength.Points(10), OfficeLength.Points(36)) { FillColor = OfficeColor.Parse(item.Color) }
            }, OfficeLength.Points(60), OfficeLength.Points(60));
            paragraph.EditRun(run => {
                var anchor = run.Descendants<DW.Anchor>().Single();
                anchor.BehindDoc = true;
                anchor.RelativeHeight = item.Z;
                anchor.RemoveAllChildren<DW.WrapSquare>();
                anchor.Append(new DW.WrapNone());
            });
        }
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(word.ToPdf().ToBytes()));
        var bitmap = Render(pdf, 1);
        AssertPixel(bitmap, 65, 65, 0, 255, 0);
        byte[] pixels = bitmap.GetPixels();
        int blackPixels = 0;
        for (int y = 72; y < 95; y++) for (int x = 72; x < 190; x++) {
            int index = (y * bitmap.Width + x) * 4;
            if (pixels[index] < 30 && pixels[index + 1] < 30 && pixels[index + 2] < 30) blackPixels++;
        }
        Assert.True(blackPixels > 30, "Earlier text must remain visible above the later behind-text drawing.");
        SaveEvidence(pdf, "behind-text-groups");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyGroupOwnsItsImagePlacementWithoutDuplicateFlowImages(bool bodyTextInSameRun) {
        string imagePath = Path.Combine(Path.GetTempPath(), "officeimo-group-image-" + Guid.NewGuid().ToString("N") + ".png");
        try {
            File.WriteAllBytes(imagePath, OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            using WordDocument word = WordDocument.Create();
            var paragraph = word.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), options: new OfficeIMO.Word.WordImageOptions { Vml = true }).Paragraph;
            paragraph.EditRun(run => {
                var shape = run.Descendants<V.Shape>().Single();
                var picture = run.GetFirstChild<W.Picture>()!;
                shape.Remove();
                shape.Style = "position:absolute;left:0;top:0;width:20;height:20";
                var group = new V.Group {
                    Style = "position:absolute;margin-left:72pt;margin-top:0pt;width:40pt;height:20pt;z-index:-1;mso-position-horizontal-relative:page",
                    CoordinateSize = "40,20"
                };
                group.Append(shape, new V.Rectangle { Style = "position:absolute;left:20;top:0;width:20;height:20", FillColor = "blue", Stroked = false });
                picture.Append(group);
                if (bodyTextInSameRun) run.Append(new W.Text("Body text"));
            });
            Assert.False(paragraph.IsImage);
            var result = word.ConvertToPdfWithEvidence();
            var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
            var image = Assert.Single(pdf.Images.GetPlacements());
            Assert.Equal(72D, image.X, 3);
            Assert.Equal(20D, image.Width, 3);
            Assert.Single(pdf.Reader.Pages());
            AssertPixel(Render(pdf, 1), 80, 90, 255, 0, 0);
            AssertPixel(Render(pdf, 1), 100, 90, 0, 0, 255);
            if (bodyTextInSameRun) Assert.Contains("Body text", pdf.Reader.Text());
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-shape-group-unsupported");
            SaveEvidence(pdf, "group-image-body-text-" + bodyTextInSameRun);
        } finally { File.Delete(imagePath); }
    }

    [Fact]
    public void LegacyGroupImagesShareTheParagraphPdfImageLimit() {
        string imagePath = Path.Combine(Path.GetTempPath(), "officeimo-group-limit-" + Guid.NewGuid().ToString("N") + ".png");
        try {
            File.WriteAllBytes(imagePath, OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            using WordDocument word = WordDocument.Create();
            var paragraph = word.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), options: new OfficeIMO.Word.WordImageOptions { Vml = true }).Paragraph;
            paragraph.EditRun(run => {
                var picture = run.GetFirstChild<W.Picture>()!;
                var shape = picture.Descendants<V.Shape>().Single();
                shape.Remove();
                shape.Style = "position:absolute;left:0;top:0;width:20;height:20";
                var second = (V.Shape)shape.CloneNode(true);
                second.Style = "position:absolute;left:20;top:0;width:20;height:20";
                var group = new V.Group {
                    Style = "position:absolute;margin-left:72pt;margin-top:0pt;width:40pt;height:20pt;z-index:-1;mso-position-horizontal-relative:page",
                    CoordinateSize = "40,20"
                };
                group.Append(shape, second);
                picture.Append(group);
            });

            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => word.ConvertToPdfWithEvidence(new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
            var allowed = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { MaxImagesPerParagraph = 2 });
            var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(allowed.Value.ToBytes()));
            Assert.Equal(2, pdf.Images.GetPlacements().Count());
        } finally { File.Delete(imagePath); }
    }

    [Fact]
    public void GroupLabelStaysInsideItsShapeAndDoesNotReplaceOrDuplicateBodyText() {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddParagraph("Body text");
        var group = new V.Group {
            Style = "position:absolute;margin-left:72pt;margin-top:24pt;width:160pt;height:30pt;z-index:-1;mso-position-horizontal-relative:page",
            CoordinateSize = "160,30"
        };
        var rectangle = new V.Rectangle {
            Style = "position:absolute;left:0;top:0;width:160;height:30", FillColor = "red", Stroked = false
        };
        rectangle.Append(new V.TextBox(new W.TextBoxContent(new W.Paragraph(new W.Run(new W.Text("GROUP LABEL"))))));
        group.Append(rectangle);
        paragraph.EditRun(run => run.Append(new W.Picture(group)));
        Assert.Null(paragraph.TextBox);
        Assert.Equal("Body text", paragraph.Text);
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        string text = pdf.Reader.Text();
        Assert.Contains("Body text", text);
        Assert.Equal(1, text.Split(new[] { "GROUP LABEL" }, StringSplitOptions.None).Length - 1);
        AssertPixel(Render(pdf, 1), 220, 120, 255, 0, 0);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-shape-group-unsupported");
        SaveEvidence(pdf, "group-label");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnsupportedInlineGroupDrawsItsFallbackPicture(bool nestedChoice) {
        using WordDocument word = WordDocument.Create();
        W.Drawing red = DetachPictureDrawing(word, OfficeColor.Red);
        W.Drawing blue = DetachPictureDrawing(word, OfficeColor.Blue);
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(72), OfficeLength.Points(72)),
            new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(72), OfficeLength.Points(0), OfficeLength.Points(72), OfficeLength.Points(72))
        });
        // A group Word cannot hand to every consumer keeps a picture of itself in the markup-compatibility fallback.
        // Compatibility markup nested in that fallback resolves to its own fallback when its choice is not understood.
        paragraph.EditRun(run => {
            var properties = run.Descendants<Wps.ShapeProperties>().First();
            properties.RemoveAllChildren<A.PresetGeometry>();
            properties.Append(new A.CustomGeometry());
            var alternate = WrapInAlternateContent(run, run.Descendants<W.Drawing>().First(), "wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
            var fallback = alternate.GetFirstChild<AlternateContentFallback>()!;
            if (!nestedChoice) {
                fallback.Append(red);
                return;
            }
            var choice = new AlternateContentChoice { Requires = "zzfuture" };
            choice.AddNamespaceDeclaration("zzfuture", "http://example.com/future-drawing");
            choice.Append(blue);
            fallback.Append(new AlternateContent(choice, new AlternateContentFallback(red)));
        });
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-shape-group-unsupported");
        AssertPixel(Render(pdf, 1), 140, 105, 255, 0, 0);
    }

    private static W.Drawing DetachPictureDrawing(WordDocument word, OfficeColor color) {
        WordParagraph pictureParagraph = word.AddParagraph();
        using (var png = new System.IO.MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, color), OfficeImageExportFormat.Png)))
            pictureParagraph.AddImage(png, OfficeLength.Points(144), OfficeLength.Points(72), new OfficeIMO.Word.WordImageOptions { FileName = "fallback.png" });
        W.Drawing? picture = null;
        pictureParagraph.EditRun(run => {
            picture = run.Descendants<W.Drawing>().First();
            picture.Remove();
        });
        pictureParagraph.Remove();
        return picture!;
    }

    private static AlternateContent WrapInAlternateContent(W.Run run, W.Drawing drawing, string prefix, string ns) {
        drawing.Remove();
        var choice = new AlternateContentChoice { Requires = prefix };
        choice.AddNamespaceDeclaration(prefix, ns);
        choice.Append(drawing);
        var alternate = new AlternateContent(choice, new AlternateContentFallback());
        run.Append(alternate);
        return alternate;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyGroupsPreserveDeclaredStackOrderRatherThanParagraphOrder(bool whitespaceOnly) {
        using WordDocument word = WordDocument.Create();
        foreach (var item in new[] { (Z: -1, Color: "green"), (Z: -2, Color: "red") }) {
            var group = new V.Group {
                Style = $"position:absolute;margin-left:72pt;margin-top:72pt;width:40pt;height:20pt;z-index:{item.Z};mso-position-horizontal-relative:page;mso-position-vertical-relative:page",
                CoordinateSize = "40,20"
            };
            group.Append(new V.Rectangle { Style = "position:absolute;left:0;top:0;width:40;height:20", FillColor = item.Color, Stroked = false });
            word.AddParagraph(whitespaceOnly ? " " : "X").EditRun(run => run.Append(new W.Picture(group)));
        }
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        SaveEvidence(pdf, "legacy-stack-order-" + whitespaceOnly);
        AssertPixel(Render(pdf, 1), 100, 80, 0, 128, 0);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-shape-group-unsupported");
    }

    // Word measures the group from the top of its paragraph, also when the text starts below the table. Where the text has no
    // room below the table, the paragraph starts the next page.
    [Theory]
    [InlineData(0, 500)]
    [InlineData(1400, 200)]
    public void ParagraphGroupKeepsItsPlaceWhenAFloatingTableMovesTheText(int tableOffset, int pageHeight) {
        using WordDocument word = WordDocument.Create();
        var table = word.AddTable(1, 1, WordTableStyle.TableGrid);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(6400) * 635)));
        table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(45D);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Floating";
        table.Edit(t => t.TableProperties!.TablePositionProperties = new W.TablePositionProperties {
            HorizontalAnchor = W.HorizontalAnchorValues.Margin, VerticalAnchor = W.VerticalAnchorValues.Text,
            TablePositionY = tableOffset, BottomFromText = 180
        });
        var paragraph = word.AddParagraph();
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(12), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("00FF00") }
        }, OfficeLength.Points(10), OfficeLength.Points(0));
        paragraph.EditRun(run => {
            var anchor = run.Descendants<DW.Anchor>().Single();
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DW.WrapSquare>();
            anchor.Append(new DW.WrapNone());
            anchor.VerticalPosition!.RelativeFrom = DW.VerticalRelativePositionValues.Paragraph;
        });
        paragraph.AddText("ANCHOR " + string.Join(" ", Enumerable.Range(0, 40).Select(index => "word" + index)));
        var result = word.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(pageHeight)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(40))
        });
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        var page = Assert.Single(pdf.Reader.Pages(), item => pdf.Reader.Text(OfficePageSelector.From(item.PageNumber)).Contains("ANCHOR"));
        var bitmap = Render(pdf, page.PageNumber);
        byte[] pixels = bitmap.GetPixels();
        int redRow = Enumerable.Range(0, bitmap.Height).First(row => pixels[(row * bitmap.Width + 15) * 4] > 250 && pixels[(row * bitmap.Width + 15) * 4 + 1] < 5);
        var span = Assert.Single(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf.ToBytes())).Pages[page.PageNumber - 1].GetTextSpans(), item => item.Text.Contains("ANCHOR"));
        Assert.InRange(redRow, 39, 41);
        Assert.InRange(pageHeight - span.Y, tableOffset == 0 ? 40D + 45D + 9D : 40D, tableOffset == 0 ? 120D : 60D);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-shape-group-unsupported");
        SaveEvidence(pdf, "floating-table-group-" + tableOffset);
    }

    [Theory]
    [InlineData(WordListStyle.Bulleted)]
    [InlineData(WordListStyle.Numbered)]
    public void ListParagraphKeepsItsGroupedDrawingAndMarker(WordListStyle listStyle) {
        using WordDocument word = WordDocument.Create();
        var paragraph = word.AddList(listStyle).AddItem("List anchor");
        paragraph.AddShapeGroup(new[] {
            new WordShapeGroupItem(OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(24), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("FF0000") },
            new WordShapeGroupItem(OfficePresetShapeType.Ellipse, OfficeLength.Points(24), OfficeLength.Points(0), OfficeLength.Points(12), OfficeLength.Points(12)) { FillColor = OfficeColor.Parse("00FF00") }
        }, OfficeLength.Points(10), OfficeLength.Points(0));
        paragraph.EditRun(run => {
            var anchor = run.Descendants<DW.Anchor>().Single();
            anchor.BehindDoc = true;
            anchor.RemoveAllChildren<DW.WrapSquare>();
            anchor.Append(new DW.WrapNone());
            anchor.VerticalPosition!.RelativeFrom = DW.VerticalRelativePositionValues.Paragraph;
        });
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        AssertPixel(Render(pdf, 1), 15, 75, 255, 0, 0);
        Assert.Contains("List anchor", pdf.Reader.Text());
        if (listStyle == WordListStyle.Numbered) Assert.Contains("1.", pdf.Reader.Text());
        else Assert.Contains("•", pdf.Reader.Text());
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-shape-group-unsupported");
        SaveEvidence(pdf, "list-group-" + listStyle);
    }

    private static OfficeRasterImage Render(PdfCore.PdfDocument pdf, int page) {
        byte[] bytes = pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(page) })[0].Bytes!;
        Assert.True(OfficePngReader.TryDecode(bytes, out var bitmap));
        return bitmap!;
    }

    private static void AssertPixel(OfficeRasterImage image, int x, int y, byte red, byte green, byte blue) {
        byte[] pixels = image.GetPixels();
        int offset = (y * image.Width + x) * 4;
        Assert.InRange(pixels[offset], Math.Max(0, red - 5), Math.Min(255, red + 5));
        Assert.InRange(pixels[offset + 1], Math.Max(0, green - 5), Math.Min(255, green + 5));
        Assert.InRange(pixels[offset + 2], Math.Max(0, blue - 5), Math.Min(255, blue + 5));
    }

    private static void SaveEvidence(PdfCore.PdfDocument pdf, string name) {
        if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is not { Length: > 0 } output) return;
        Directory.CreateDirectory(output);
        pdf.Save(Path.Combine(output, name + ".pdf"));
        foreach (var page in pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 96 / 96D }))
            File.WriteAllBytes(Path.Combine(output, name + "-" + page.PageNumber + ".png"), page.Bytes!);
    }
}
