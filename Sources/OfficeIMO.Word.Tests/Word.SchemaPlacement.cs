using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests;

/// <summary>Word silently ignores settings written at a place the format does not allow, so these check the saved markup.</summary>
public sealed class WordSchemaPlacementTests {
    private static readonly byte[] Pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=");

    private static void WithSaved(WordDocument document, Action<MainDocumentPart> check, bool validate = true) {
        using var stream = new MemoryStream(document.ToBytes(), writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        if (validate) Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package).Select(error => error.Description));
        check(package.MainDocumentPart!);
    }

    [Fact]
    public void SectionSettingsKeepTheirOrderWhateverIsSetFirst() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Text");
        WordSection section = document.Sections[0];
        section.VerticalAlignment = OfficeSectionVerticalAlignment.Center;
        section.PageSetup.DifferentFirstPage = true;
        section.ColumnCount = 2;
        section.PageSetup.Margins.Type = WordMargin.Narrow;
        section.Borders.TopStyle = WordBorderStyle.Single;

        WithSaved(document, main => {
            SectionProperties saved = main.Document!.Body!.GetFirstChild<SectionProperties>()!;
            Assert.NotNull(saved.GetFirstChild<PageBorders>()?.TopBorder);
            Assert.NotNull(saved.GetFirstChild<TitlePage>());
        });
    }

    [Fact]
    public void SectionSettingsInsideAlternateContentAreReadAndReplacedInPlace() {
        using WordDocument created = WordDocument.Create();
        created.AddParagraph("Text");
        using var stream = new MemoryStream();
        created.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            SectionProperties section = package.MainDocumentPart!.Document!.Body!.GetFirstChild<SectionProperties>()!;
            section.InnerXml = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                "<mc:Fallback><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:docGrid w:linePitch=\"360\"/></mc:Fallback></mc:AlternateContent>";
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
        WordSection loaded = document.Sections[0];

        for (int pass = 0; pass < 2; pass++) {
            loaded.PageSetup.Margins.Type = WordMargin.Narrow;
            loaded.ColumnCount = 2;
            loaded.ColumnsSpace = OfficeLength.Points(12);
            loaded.PageSetup.DifferentFirstPage = true;
        }

        Assert.Equal(WordMargin.Narrow, loaded.PageSetup.Margins.Type);
        Assert.Equal(2, loaded.ColumnCount);
        Assert.True(loaded.PageSetup.DifferentFirstPage);
        using var saved = new MemoryStream(document.ToBytes(), writable: false);
        using WordprocessingDocument reopened = WordprocessingDocument.Open(saved, false);
        string markup = reopened.MainDocumentPart!.Document!.Body!.OuterXml;
        foreach (string name in new[] { "<w:pgMar ", "<w:cols ", "<w:titlePg" })
            Assert.Equal(1, markup.Split(new[] { name }, StringSplitOptions.None).Length - 1);
        loaded.PageSetup.DifferentFirstPage = false;
        Assert.False(loaded.PageSetup.DifferentFirstPage);
    }

    [Fact]
    public void ABackgroundPictureIsSavedAsTheVmlFillWordReads() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Text");
        document.Background.Image(new MemoryStream(Pixel));
        document.Background.Image(new MemoryStream(Pixel), OfficeLength.Points(300), OfficeLength.Points(200));

        WithSaved(document, main => {
            V.Background background = Assert.IsType<V.Background>(Assert.Single(main.Document!.DocumentBackground!.ChildElements));
            V.Fill fill = Assert.Single(background.Elements<V.Fill>());
            Assert.Equal("300pt,200pt", fill.Size!.Value);
            Assert.IsType<ImagePart>(main.GetPartById(fill.RelationshipId!.Value!));
        });
    }

    [Fact]
    public void AnOlderBackgroundDrawingSurvivesAnEditAndIsReplacedByANewPicture() {
        using WordDocument created = WordDocument.Create();
        created.AddParagraph("Text");
        created.Background.Image(new MemoryStream(Pixel));
        using var stream = new MemoryStream();
        created.Save(stream);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            DocumentBackground background = package.MainDocumentPart!.Document!.DocumentBackground!;
            string image = background.Descendants<V.Fill>().Single().RelationshipId!.Value!;
            background.InnerXml = "<w:drawing xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
                "<wp:extent cx=\"914400\" cy=\"914400\"/><wp:docPr id=\"9\" name=\"Background\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"9\" name=\"Background\"/><pic:cNvPicPr/></pic:nvPicPr>" +
                "<pic:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"" + image + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
        document.AddParagraph("Edited");
        WithSaved(document, main => {
            string image = System.Xml.Linq.XElement.Parse(main.Document!.DocumentBackground!.OuterXml).Descendants().Single(node => node.Name.LocalName == "blip")
                .Attributes().Single(attribute => attribute.Name.LocalName == "embed").Value;
            Assert.IsType<ImagePart>(main.GetPartById(image));
        }, validate: false);
        Assert.NotEmpty(document.ToPdf().ToBytes());

        document.Background.Image(new MemoryStream(Pixel));
        WithSaved(document, main => Assert.IsType<V.Background>(Assert.Single(main.Document!.DocumentBackground!.ChildElements)));
    }

    [Fact]
    public void ADrawingShapeKeepsItsRotation() {
        using WordDocument document = WordDocument.Create();
        WordShape shape = document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(40));
        Assert.Null(shape.Rotation);
        shape.Rotation = 30.5;

        WithSaved(document, main => Assert.Equal(1830000, Assert.Single(main.Document!.Descendants<A.Transform2D>()).Rotation!.Value));
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordShape reopened = Assert.Single(loaded.Paragraphs, paragraph => paragraph.IsShape).Shape!;
        Assert.Equal(30.5, reopened.Rotation);
        reopened.Rotation = null;
        Assert.Null(reopened.Rotation);
    }

    [Theory]
    [InlineData(30, 137176, 257948)]
    [InlineData(90, 0, 0)]
    public void ATurnedPictureGetsRoomForItsCorners(double angle, long horizontal, long vertical) {
        using WordDocument document = WordDocument.Create();
        document.AddImage(new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")),
            OfficeLength.Points(100), OfficeLength.Points(70));
        WordImage image = Assert.Single(document.Images);
        image.Rotation = angle;
        image.Width = OfficeLength.Points(100);

        WithSaved(document, main => {
            DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent room = main.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent>().Single();
            Assert.Equal((horizontal, vertical, horizontal, vertical), (room.LeftEdge!.Value, room.TopEdge!.Value, room.RightEdge!.Value, room.BottomEdge!.Value));
        });
        image.Rotation = null;
        WithSaved(document, main => Assert.Equal(0L, main.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent>().Single().TopEdge!.Value));
    }

    [Fact]
    public void ResizingATurnedShapeKeepsRoomForItsCorners() {
        using WordDocument document = WordDocument.Create();
        document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(200), OfficeLength.Points(140));
        WordShape shape = Assert.Single(document.Paragraphs, paragraph => paragraph.IsShape).Shape!;
        (long, long) before = Room();
        shape.Rotation = 30;
        shape.Width = OfficeLength.Points(100);
        shape.Height = OfficeLength.Points(70);
        Assert.Equal((before.Item1 + 137176L, before.Item2 + 257948L), Room());
        shape.Rotation = null;
        Assert.Equal(before, Room());

        (long, long) Room() {
            (long, long) room = default;
            WithSaved(document, main => {
                var extent = main.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent>().SingleOrDefault();
                room = (extent?.LeftEdge?.Value ?? 0L, extent?.TopEdge?.Value ?? 0L);
            });
            return room;
        }
    }

    [Fact]
    public void AShadowMarginStaysWhenTheFileHasNoRoomForTheAngle() {
        using WordDocument document = WordDocument.Create();
        document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(70));
        document.Paragraphs[0].Edit(paragraph => {
            paragraph.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent>().ToList().ForEach(extent => extent.Remove());
            paragraph.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>().Single().InsertAfterSelf(
                new DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent { LeftEdge = 20000L, TopEdge = 20000L, RightEdge = 20000L, BottomEdge = 20000L });
            paragraph.Descendants<DocumentFormat.OpenXml.Drawing.Transform2D>().Single().Rotation = 30 * 60000;
        });
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordShape shape = loaded.Paragraphs.First(paragraph => paragraph.IsShape).Shape!;

        shape.Rotation = null;
        Assert.Equal(20000L, Top());
        shape.Rotation = 30;
        Assert.Equal(20000L + 257948L, Top());
        shape.Rotation = null;
        Assert.Equal(20000L, Top());

        long Top() {
            using var saved = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);
            return saved.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.EffectExtent>().Single().TopEdge!.Value;
        }
    }

    [Fact]
    public void TurningOneShapeOfACanvasLeavesItsFrameAlone() {
        using WordDocument document = WordDocument.Create();
        document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(40));
        document.Paragraphs[0].Edit(paragraph => {
            string xml = paragraph.InnerXml;
            int start = xml.IndexOf("<wps:wsp", StringComparison.Ordinal), end = xml.IndexOf("</wps:wsp>", StringComparison.Ordinal) + "</wps:wsp>".Length;
            string shapes = xml.Substring(start, end - start);
            const string canvas = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
            paragraph.InnerXml = (xml.Substring(0, start) + "<wpc:wpc xmlns:wpc=\"" + canvas + "\"><wpc:bg/><wpc:whole/>" + shapes + shapes + "</wpc:wpc>" + xml.Substring(end))
                .Replace("uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"", "uri=\"" + canvas + "\"");
        });
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordShape shape = loaded.Paragraphs.First(paragraph => paragraph.IsShape).Shape!;

        shape.Rotation = 30;

        using var saved = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);
        var frame = saved.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>().Single();
        Assert.Equal(new[] { 30 * 60000, 0 }, frame.Descendants<DocumentFormat.OpenXml.Drawing.Transform2D>().Select(transform => transform.Rotation?.Value ?? 0));
        Assert.Equal(0L, frame.EffectExtent?.TopEdge?.Value ?? 0L);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RotatingALoadedShapeAlsoTurnsItsOlderCopy(bool twoShapes) {
        using WordDocument created = WordDocument.Create();
        created.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(40));
        created.Paragraphs[0].Edit(paragraph => {
            string run = paragraph.InnerXml;
            string drawing = run.Substring(run.IndexOf("<w:drawing", StringComparison.Ordinal));
            drawing = drawing.Substring(0, drawing.IndexOf("</w:drawing>", StringComparison.Ordinal) + "</w:drawing>".Length);
            paragraph.InnerXml = run.Replace(drawing, "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
                "<mc:Choice Requires=\"wps\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" + drawing + (twoShapes ? drawing : "") +
                "</mc:Choice><mc:Fallback><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:100pt;height:40pt;rotation:15\"/></w:pict>" + (twoShapes ? "<w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"rotation:15\"/></w:pict>" : "") + "</mc:Fallback></mc:AlternateContent>");
        });
        using WordDocument loaded = WordDocument.Load(new MemoryStream(created.ToBytes()));
        WordShape shape = loaded.Paragraphs.First(paragraph => paragraph.IsShape).Shape!;

        shape.Rotation = 30;
        if (twoShapes) {
            // Which copy belongs to the shape is unknown, so both stay as they are.
            Assert.Contains("style=\"width:100pt;height:40pt;rotation:15\"", SavedXml());
            return;
        }
        Assert.Contains("style=\"width:100pt;height:40pt;rotation:30\"", SavedXml());
        shape.Rotation = null;
        Assert.Contains("style=\"width:100pt;height:40pt\"", SavedXml());

        string SavedXml() {
            using var saved = WordprocessingDocument.Open(new MemoryStream(loaded.ToBytes()), false);
            return saved.MainDocumentPart!.Document!.OuterXml;
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PageBordersMadeOfPicturesAreMeasuredInWholePoints(bool styleFirst) {
        using WordDocument document = WordDocument.Create();
        WordBorders borders = document.Sections[0].Borders;
        if (styleFirst) borders.TopStyle = WordBorderStyle.Apples;
        borders.TopSize = OfficeLength.Points(20);
        borders.TopStyle = WordBorderStyle.Apples;
        Assert.Equal(20, borders.TopSize!.Value.ToPoints());
        WithSaved(document, main => Assert.Equal(20U, Assert.Single(main.Document!.Descendants<TopBorder>()).Size!.Value));

        borders.TopStyle = WordBorderStyle.Double;
        Assert.Equal(20, borders.TopSize!.Value.ToPoints());
        WithSaved(document, main => Assert.Equal(160U, Assert.Single(main.Document!.Descendants<TopBorder>()).Size!.Value));
    }

    [Theory]
    [InlineData(OfficeCalloutKind.Info)]
    [InlineData(OfficeCalloutKind.Success)]
    [InlineData(OfficeCalloutKind.Warning)]
    [InlineData(OfficeCalloutKind.Danger)]
    public void CalloutTextIsReadableOnItsFill(OfficeCalloutKind kind) {
        foreach (OfficeTheme theme in new[] { OfficeTheme.Default, OfficeTheme.Dark }) {
            using WordDocument document = WordDocument.Create();
            document.AddCallout(kind, "Title\nMore title", "Body\nMore body", theme);
            WordParagraph[] texts = document.Paragraphs.Where(paragraph => paragraph.Text.Trim().Length > 0).ToArray();
            Assert.Equal(4, texts.Length);
            Assert.Equal(new[] { true, true, false, false }, texts.Select(text => text.Bold));
            Assert.All(texts, text => {
                double ratio = OfficeColorContrast.ContrastRatio(text.Color!.Value, text.ParagraphFillColor!.Value);
                Assert.True(ratio >= 4.5, $"{kind}: {text.Color} on {text.ParagraphFillColor} has contrast {ratio:0.0}");
            });
        }
    }
}
