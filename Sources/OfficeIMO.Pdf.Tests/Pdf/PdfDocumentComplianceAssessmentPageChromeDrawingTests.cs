using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentComplianceAssessmentTests {

    [Fact]
    public void HeaderFooterImageAlternativeTextEmitsMarkedFigureContent() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .Header(header => header.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12), new PdfImageStyle { AltText = "Header logo" }))
            .Footer(footer => footer.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12), new PdfImageStyle { AltText = "Footer logo" }))
            .Paragraph(paragraph => paragraph.AddText("Header and footer image marked content."))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/Figure << /Alt <486561646572206C6F676F> >> BDC", content, StringComparison.Ordinal);
        Assert.Contains("/Figure << /Alt <466F6F746572206C6F676F> >> BDC", content, StringComparison.Ordinal);
    }

    [Fact]
    public void DecorativeBackgroundAndWatermarkImagesEmitArtifactMarkedContent() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .BackgroundImage(CreateMinimalRgbPng(), OfficeIMO.OfficeImageFit.Stretch, opacity: 0.2)
            .Watermark(PdfTestWatermarks.Image(CreateMinimalRgbPng(), 80, 40, opacity: 0.2))
            .Paragraph(paragraph => paragraph.AddText("Decorative image artifact marked content."))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.True(CountOccurrences(content, "/Artifact << /Type /Layout >> BDC") >= 2);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedHeaderFooterImagesWithoutAlternativeTextEmitArtifactMarkedContent() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Header(header => header.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12)))
            .Footer(footer => footer.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12)))
            .Paragraph(paragraph => paragraph.AddText("Header and footer decorative images."))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.True(CountOccurrences(content, "/Artifact << /Type /Layout >> BDC") >= 2);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedDecorativePageChromeEmitsArtifactMarkedContent() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Background(global::OfficeIMO.OfficeColor.White)
            .BackgroundImage(CreateMinimalRgbPng(), OfficeIMO.OfficeImageFit.Stretch, opacity: 0.2)
            .Watermark(PdfTestWatermarks.Text("DRAFT", fontSize: 48, opacity: 0.18))
            .PageBorder(inset: 30, opacity: 0.4)
            .Paragraph(paragraph => paragraph.AddText("Decorative page chrome artifact marked content."))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.True(CountOccurrences(content, "/Artifact << /Type /Layout >> BDC") >= 4);
        Assert.Contains("/Type /StructElem /S /Document", content, StringComparison.Ordinal);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TaggedRunningHeaderFooterTextEmitsArtifactMarkedContent(bool contentStory) {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Header(header => {
                if (contentStory) header.Content(content => content.Paragraph(paragraph => paragraph.AddText("Running header")), global::OfficeIMO.OfficeLength.Points(24D));
                else header.Text("Running header");
            })
            .Footer(footer => {
                if (contentStory) footer.Content(content => content.Paragraph(paragraph => paragraph.AddText("Running footer")), global::OfficeIMO.OfficeLength.Points(24D));
                else footer.Text("Page {page} of {pages}");
            })
            .Paragraph(paragraph => paragraph.AddText("Body text remains structured."))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/Artifact << /Type /Pagination /Subtype /Header >> BDC", content, StringComparison.Ordinal);
        Assert.Contains("/Artifact << /Type /Pagination /Subtype /Footer >> BDC", content, StringComparison.Ordinal);
        Assert.DoesNotContain("/Artifact BMC", content, StringComparison.Ordinal);
        Assert.Contains("/P << /MCID", content, StringComparison.Ordinal);
        Assert.Contains("/Type /StructElem /S /Document", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedRunningHeaderFooterShapesArePaginationArtifacts() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Header(header => header.Shape(CreateComplianceShape()))
            .Footer(footer => footer.Shape(CreateComplianceShape()))
            .Paragraph(paragraph => paragraph.AddText("Body text remains structured."))
            .ToBytes();

        string content = Encoding.ASCII.GetString(pdf);
        Assert.Contains("/Artifact << /Type /Pagination >> BDC", content, StringComparison.Ordinal);
        Assert.DoesNotContain("/Artifact BMC", content, StringComparison.Ordinal);
        Assert.Contains("/P << /MCID", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedHorizontalRulesEmitArtifactMarkedContent() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Paragraph(paragraph => paragraph.AddText("Before top-level rule."))
            .HR(thickness: 1.2, color: global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184), spacingBefore: 2, spacingAfter: 2)
            .Paragraph(paragraph => paragraph.AddText("After top-level rule."))
            .Compose(document => document.Page(page => page.Content(content => content.Row(row => row
                .PercentColumn(100, column => column
                    .Paragraph(paragraph => paragraph.AddText("Before row rule."))
                    .HorizontalRule(thickness: global::OfficeIMO.OfficeLength.Points(0.8), color: global::OfficeIMO.OfficeColor.FromRgb(203, 213, 225), spacingBefore: global::OfficeIMO.OfficeLength.Points(2), spacingAfter: global::OfficeIMO.OfficeLength.Points(2))
                    .Paragraph(paragraph => paragraph.AddText("After row rule.")))))))
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.True(CountOccurrences(content, "/Artifact << /Type /Layout >> BDC") >= 2);
        Assert.True(CountOccurrences(content, "/P << /MCID") >= 4);
        Assert.Contains("/Type /StructElem /S /Document", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedDecorativeLayoutChromeEmitsArtifactMarkedContent() {
        var panelStyle = new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0.8),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))};
        PdfTableStyle tableStyle = PdfTableStyles.Minimal();
        tableStyle.HeaderRowCount = 1;
        tableStyle.HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(229, 231, 235);
        tableStyle.BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252);
        tableStyle.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184);
        tableStyle.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.7);
        tableStyle.RowSeparatorColor = global::OfficeIMO.OfficeColor.FromRgb(203, 213, 225);
        tableStyle.RowSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0.5);
        tableStyle.CellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
            [(1, 1)] = global::OfficeIMO.OfficeColor.FromRgb(220, 252, 231)
        };
        tableStyle.CellBorders = new Dictionary<(int Row, int Column), PdfCellBorder> {
            [(1, 1)] = new PdfCellBorder {
                Color = global::OfficeIMO.OfficeColor.FromRgb(22, 163, 74),
                Width = global::OfficeIMO.OfficeLength.Points(0.8)
            }
        };

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Panel(panel => panel.Paragraph(paragraph => paragraph.AddText("Decorative panel chrome.")), panelStyle)
            .Table(new[] {
                new[] { "Name", "Status" },
                new[] { "Alpha", "Ready" },
                new[] { "Beta", "Done" }
            }, style: tableStyle)
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/Artifact << /Type /Layout >> BDC", content, StringComparison.Ordinal);
        AssertPaintIsMarked(content);
        Assert.Contains("/P << /MCID", content, StringComparison.Ordinal);
        Assert.Contains("/TH << /MCID", content, StringComparison.Ordinal);
        Assert.Contains("/TD << /MCID", content, StringComparison.Ordinal);
        Assert.Contains("/Type /StructElem /S /Table", content, StringComparison.Ordinal);
        Assert.Contains("/Type /StructElem /S /TD", content, StringComparison.Ordinal);
    }

    // Every fill and stroke of a tagged page belongs to an artifact or to a structure element.
    private static void AssertPaintIsMarked(string content) {
        int depth = 0, painted = 0;
        foreach (string line in content.Split('\n')) {
            if (line.EndsWith(" BDC", StringComparison.Ordinal)) depth++;
            else if (line == "EMC") depth--;
            else if (line.EndsWith(" re f", StringComparison.Ordinal) || line.EndsWith(" S", StringComparison.Ordinal)) {
                painted++;
                Assert.True(depth > 0, line);
            }
        }
        Assert.Equal(0, depth);
        Assert.True(painted > 8);
    }

    [Fact]
    public void TaggedShapeAndDrawingAlternativeTextEmitFigureStructureReferences() {
        OfficeShape shape = CreateComplianceShape();
        OfficeDrawing drawing = new OfficeDrawing(36, 18)
            .AddShape(CreateComplianceShape(36, 18), 0, 0);

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Shape(shape, style: new PdfDrawingStyle {
                AltText = "Risk status badge"
            }, linkUri: "https://officeimo.net/shape", linkContents: "Risk shape")
            .Drawing(drawing, style: new PdfDrawingStyle {
                AltText = "Approval workflow diagram"
            }, linkUri: "https://officeimo.net/drawing", linkContents: "Approval drawing")
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/MarkInfo << /Marked true >>", content, StringComparison.Ordinal);
        Assert.Contains("/StructParents 0", content, StringComparison.Ordinal);
        Assert.Equal(2, CountOccurrences(content, "/Subtype /Link"));
        Assert.Contains("/Figure << /Alt <5269736B20737461747573206261646765> /MCID 0 >> BDC", content, StringComparison.Ordinal);
        Assert.Contains("/Figure << /Alt <417070726F76616C20776F726B666C6F77206469616772616D> /MCID 1 >> BDC", content, StringComparison.Ordinal);
        Assert.Contains("/Type /StructElem /S /Figure", content, StringComparison.Ordinal);
        Assert.Matches(@"/Type /StructElem /S /Figure /P \d+ 0 R /Pg \d+ 0 R /K \[0 << /Type /OBJR /Obj \d+ 0 R >>\] /Alt", content);
        Assert.Matches(@"/Type /StructElem /S /Figure /P \d+ 0 R /Pg \d+ 0 R /K \[1 << /Type /OBJR /Obj \d+ 0 R >>\] /Alt", content);
        Assert.Contains("/ParentTree", content, StringComparison.Ordinal);
        Assert.Matches(@"/Nums \[0 \[(?<shape>\d+) 0 R (?<drawing>\d+) 0 R\] 1 \k<shape> 0 R 2 \k<drawing> 0 R\]", content);
    }

    [Fact]
    public void TaggedDrawingAlternativeTextOwnsNestedImageSemantics() {
        var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 24D, 12D));
        OfficeDrawing drawing = new OfficeDrawing(24D, 12D)
            .AddImage(PdfPngTestImages.CreateRgbPng(1, 1), "image/png", projection, new OfficeDrawingImageOptions { AltText = "Nested image alternative text" });

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Drawing(drawing, style: new PdfDrawingStyle { AltText = "Composite drawing alternative text" })
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);
        Assert.Equal(1, CountOccurrences(content, "/Figure << /Alt"));
        Assert.Contains("/Alt <436F6D706F736974652064726177696E6720616C7465726E61746976652074657874>", content, StringComparison.Ordinal);
        Assert.DoesNotContain("4E657374656420696D61676520616C7465726E61746976652074657874", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedEffectDrawing_AssignsNestedImageMarkedContentToItsFormXObject() {
        var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 24D, 12D));
        OfficeDrawing source = new OfficeDrawing(24D, 12D)
            .AddImage(PdfPngTestImages.CreateRgbPng(1, 1), "image/png", projection, new OfficeDrawingImageOptions { AltText = "Nested image alternative text" });
        OfficeDrawing drawing = new OfficeDrawing(48D, 24D)
            .AddEffectDrawing(source, OfficeTransform.Scale(2D, 2D));

        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Drawing(drawing);
        byte[] pdf = document.ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);
        Assert.Equal(1, CountOccurrences(content, "/StructParents"));
        Assert.Contains("/StructParents 0", content, StringComparison.Ordinal);
        Assert.Matches(@"/Type /StructElem /S /Figure[\s\S]+?/K << /Type /MCR /Pg \d+ 0 R /Stm (?<form>\d+) 0 R /MCID 0 >>", content);
        Assert.Matches(@"/Nums \[0 \[(?<figure>\d+) 0 R\]\]", content);
        Assert.Equal(
            PdfComplianceRequirementStatus.Satisfied,
            document.AssessCompliance(PdfComplianceProfile.PdfUa1).FindRequirement("generated-drawing-alternate-text")!.Status);
    }

    [Fact]
    public void ImageOnlyDrawingWithDecorativeChildIsAnArtifactForCompliance() {
        var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 24D, 12D));
        OfficeDrawing drawing = new OfficeDrawing(24D, 12D)
            .AddImage(PdfPngTestImages.CreateRgbPng(1, 1), "image/png", projection, new OfficeDrawingImageOptions { Decorative = true });
        PdfDocument[] documents = {
            PdfDocument.Create().Drawing(drawing),
            PdfDocument.Create().Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(12D)))
        };

        foreach (PdfDocument document in documents) {
            PdfComplianceReadinessReport report = document.AssessCompliance(PdfComplianceProfile.PdfUa1);

            Assert.Equal(PdfComplianceRequirementStatus.Satisfied, report.FindRequirement("generated-image-alternate-text")!.Status);
            Assert.Equal(PdfComplianceRequirementStatus.Satisfied, report.FindRequirement("generated-drawing-alternate-text")!.Status);
        }
    }

    [Fact]
    public void ImageOnlyDrawingUsesChildAlternativeTextForCompliance() {
        var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 24D, 12D));
        OfficeDrawing drawing = new OfficeDrawing(24D, 12D)
            .AddImage(PdfPngTestImages.CreateRgbPng(1, 1), "image/png", projection, new OfficeDrawingImageOptions { AltText = "Nested image alternative text" });
        PdfDocument[] documents = {
            PdfDocument.Create().Drawing(drawing),
            PdfDocument.Create().Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(12D)))
        };

        foreach (PdfDocument document in documents) {
            PdfComplianceReadinessReport report = document.AssessCompliance(PdfComplianceProfile.PdfUa1);

            Assert.Equal(PdfComplianceRequirementStatus.Satisfied, report.FindRequirement("generated-image-alternate-text")!.Status);
            Assert.Equal(PdfComplianceRequirementStatus.Satisfied, report.FindRequirement("generated-drawing-alternate-text")!.Status);
            Assert.Equal(PdfComplianceRequirementStatus.Satisfied, report.FindRequirement("alternate-text")!.Status);
        }
    }

    [Fact]
    public void DecorativeDrawingSuppressesNestedImageSemanticsWithoutTaggedStructure() {
        var projection = new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 24D, 12D));
        OfficeDrawing drawing = new OfficeDrawing(24D, 12D)
            .AddImage(PdfPngTestImages.CreateRgbPng(1, 1), "image/png", projection, new OfficeDrawingImageOptions { AltText = "Nested image alternative text" });

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Drawing(drawing, style: new PdfDrawingStyle { Decorative = true })
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
        Assert.DoesNotContain("4E657374656420696D61676520616C7465726E61746976652074657874", content, StringComparison.Ordinal);
    }

    [Fact]
    public void TaggedDecorativeShapeAndDrawingEmitArtifactMarkedContent() {
        OfficeDrawing drawing = new OfficeDrawing(36, 18)
            .AddShape(CreateComplianceShape(36, 18), 0, 0);

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Shape(CreateComplianceShape(), style: new PdfDrawingStyle {
                Decorative = true
            })
            .Drawing(drawing, style: new PdfDrawingStyle {
                Decorative = true
            })
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(pdf);

        Assert.True(CountOccurrences(content, "/Artifact << /Type /Layout >> BDC") >= 2);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
        Assert.Contains("/StructTreeRoot", content, StringComparison.Ordinal);
    }

}
