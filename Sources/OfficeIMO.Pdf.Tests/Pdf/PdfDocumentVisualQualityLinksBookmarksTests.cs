using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Fact]
    public void LinkAnnotations_RenderForParagraphHeadingAndTableCells() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .H1("Heading link", linkUri: "https://evotec.xyz/heading", linkContents: "Heading (metadata)")
            .Paragraph(p => {
                p.AddText("Visit ");
                p.AddHyperlink("paragraph link", "https://evotec.xyz/paragraph", contents: "Paragraph \\ metadata");
                p.AddText(" for details.");
            })
            .Table(new[] {
                new[] { PdfTableCell.TextCell("Name"), PdfTableCell.TextCell("Url") },
                new[] { PdfTableCell.TextCell("OfficeIMO"), PdfTableCell.TextCell("Open", "https://evotec.xyz/table") }
            })
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);

        Assert.Contains("/Annots [", pdf, StringComparison.Ordinal);
        Assert.Equal(3, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(3, CountOccurrences(pdf, "/S /URI"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/heading)"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/paragraph)"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/table)"));
        Assert.Equal(3, CountOccurrences(pdf, "/Contents ("));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Heading \\(metadata\\))"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Paragraph \\\\ metadata)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Open)"));

        var rectangles = ExtractLinkRectangles(pdf);
        Assert.Equal(3, rectangles.Count);
        foreach (var rect in rectangles) {
            Assert.True(rect.X2 > rect.X1, "Link annotation rectangle must have positive width.");
            Assert.True(rect.Y2 > rect.Y1, "Link annotation rectangle must have positive height.");
            Assert.InRange(rect.X1, 0, 612);
            Assert.InRange(rect.X2, 0, 612);
            Assert.InRange(rect.Y1, 0, 792);
            Assert.InRange(rect.Y2, 0, 792);
        }
    }

    [Fact]
    public void ImageLink_RendersAnnotationFromFinalImagePlacement() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Image(CreateMinimalRgbPng(), 80, 40, OfficeAlignment.Center, fit: OfficeImageFit.Contain, linkUri: "https://evotec.xyz/image", linkContents: "Image metadata")
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/image)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Image metadata)"));
        Assert.InRange(rect.X1, 89.5, 90.5);
        Assert.InRange(rect.X2, 129.5, 130.5);
        Assert.InRange(rect.Y1, 109.5, 110.5);
        Assert.InRange(rect.Y2, 149.5, 150.5);
    }

    [Fact]
    public void RowColumnImageLink_RendersLinkAnnotation() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), new PdfImageStyle { Alignment = OfficeAlignment.Right }, linkUri: "https://evotec.xyz/column-image", linkContents: "Column image"))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-image)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column image)"));
        Assert.True(rect.X2 > rect.X1, "Row-column image link annotation rectangle must have positive width.");
        Assert.True(rect.Y2 > rect.Y1, "Row-column image link annotation rectangle must have positive height.");
        Assert.InRange(rect.X2, 185.5, 190.5);
    }

    [Fact]
    public void ShapeLink_RendersAnnotationFromFinalShapePlacement() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var shape = OfficeShape.Rectangle(40, 20);

        byte[] bytes = PdfDocument.Create(options)
            .Shape(shape, OfficeAlignment.Right, linkUri: "https://evotec.xyz/shape", linkContents: "Shape metadata")
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/shape)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Shape metadata)"));
        Assert.InRange(rect.X1, 149.5, 150.5);
        Assert.InRange(rect.X2, 189.5, 190.5);
        Assert.InRange(rect.Y1, 129.5, 130.5);
        Assert.InRange(rect.Y2, 149.5, 150.5);
    }

    [Fact]
    public void ConvenienceVectorLink_RendersAnnotationFromFinalPlacement() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Rectangle(40, 20, alignment: OfficeAlignment.Center, linkUri: "https://evotec.xyz/rectangle", linkContents: "Rectangle metadata")
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/rectangle)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Rectangle metadata)"));
        Assert.InRange(rect.X1, 89.5, 90.5);
        Assert.InRange(rect.X2, 129.5, 130.5);
        Assert.InRange(rect.Y1, 129.5, 130.5);
        Assert.InRange(rect.Y2, 149.5, 150.5);
    }

    [Fact]
    public void ComposeConvenienceVectorLinks_RenderLinkAnnotations() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content => content
                        .Item(item => item.Rectangle(global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(20), alignment: OfficeAlignment.Center, linkUri: "https://evotec.xyz/item-rectangle", linkContents: "Item rectangle"))
                        .Item(item => item.Element(element => element.Content(nested =>
                            nested.Ellipse(global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(18), alignment: OfficeAlignment.Right, spacingBefore: global::OfficeIMO.OfficeLength.Points(4), linkUri: "https://evotec.xyz/element-ellipse", linkContents: "Element ellipse")))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rectangles = ExtractLinkRectangles(pdf);

        Assert.Equal(2, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/item-rectangle)"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/element-ellipse)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Item rectangle)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Element ellipse)"));
        Assert.Equal(2, rectangles.Count);
        Assert.All(rectangles, rect => {
            Assert.True(rect.X2 > rect.X1, "Compose vector link annotation rectangle must have positive width.");
            Assert.True(rect.Y2 > rect.Y1, "Compose vector link annotation rectangle must have positive height.");
        });
    }

    [Fact]
    public void DrawingLink_RendersAnnotationFromFinalDrawingPlacement() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var drawing = new OfficeDrawing(60, 30)
            .AddShape(OfficeShape.Rectangle(60, 30), 0, 0);

        byte[] bytes = PdfDocument.Create(options)
            .Drawing(drawing, OfficeAlignment.Center, linkUri: "https://evotec.xyz/drawing", linkContents: "Drawing metadata")
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/drawing)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Drawing metadata)"));
        Assert.InRange(rect.X1, 79.5, 80.5);
        Assert.InRange(rect.X2, 139.5, 140.5);
        Assert.InRange(rect.Y1, 119.5, 120.5);
        Assert.InRange(rect.Y2, 149.5, 150.5);
    }

    [Fact]
    public void RowColumnConvenienceVectorLinks_RenderLinkAnnotations() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .Rectangle(global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(18), alignment: OfficeAlignment.Right, linkUri: "https://evotec.xyz/column-rectangle", linkContents: "Column rectangle")
                                .Ellipse(global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(18), alignment: OfficeAlignment.Right, spacingBefore: global::OfficeIMO.OfficeLength.Points(4), linkUri: "https://evotec.xyz/column-ellipse", linkContents: "Column ellipse"))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rectangles = ExtractLinkRectangles(pdf);

        Assert.Equal(2, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-rectangle)"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-ellipse)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column rectangle)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column ellipse)"));
        Assert.Equal(2, rectangles.Count);
        Assert.All(rectangles, rect => {
            Assert.True(rect.X2 > rect.X1, "Row-column convenience vector link annotation rectangle must have positive width.");
            Assert.True(rect.Y2 > rect.Y1, "Row-column convenience vector link annotation rectangle must have positive height.");
        });
    }

    [Fact]
    public void RowColumnShapeAndDrawingLinks_RenderLinkAnnotations() {
        var drawing = new OfficeDrawing(24, 18)
            .AddShape(OfficeShape.Rectangle(24, 18), 0, 0);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .Shape(OfficeShape.Rectangle(24, 18), OfficeAlignment.Right, linkUri: "https://evotec.xyz/column-shape", linkContents: "Column shape")
                                .Drawing(drawing, OfficeAlignment.Right, spacingBefore: global::OfficeIMO.OfficeLength.Points(4), linkUri: "https://evotec.xyz/column-drawing", linkContents: "Column drawing"))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rectangles = ExtractLinkRectangles(pdf);

        Assert.Equal(2, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-shape)"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-drawing)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column shape)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column drawing)"));
        Assert.Equal(2, rectangles.Count);
        Assert.All(rectangles, rect => {
            Assert.True(rect.X2 > rect.X1, "Row-column vector link annotation rectangle must have positive width.");
            Assert.True(rect.Y2 > rect.Y1, "Row-column vector link annotation rectangle must have positive height.");
        });
    }

    [Fact]
    public void WrappedHeadingLink_RendersAnnotationForEachVisualLine() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(140), global::OfficeIMO.OfficeLength.Points(160)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] bytes = PdfDocument.Create(options)
            .H3("WWWWWWWW", linkUri: "https://evotec.xyz/wrapped-heading", linkContents: "Wrapped heading")
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        int linkCount = CountOccurrences(pdf, "/URI (https://evotec.xyz/wrapped-heading)");
        var rectangles = ExtractLinkRectangles(pdf);

        Assert.True(linkCount > 1, "Expected a wrapped heading link to emit one annotation per visual line.");
        Assert.Equal(linkCount, rectangles.Count);
        Assert.Equal(linkCount, CountOccurrences(pdf, "/Contents (Wrapped heading)"));
        Assert.All(rectangles, rect => {
            Assert.True(rect.X2 > rect.X1, "Heading link annotation rectangle must have positive width.");
            Assert.True(rect.Y2 > rect.Y1, "Heading link annotation rectangle must have positive height.");
            Assert.InRange(rect.X1, options.PageSetup.Margins.Left.ToPoints() - 0.5, options.PageSetup.Size.Width.ToPoints() - options.PageSetup.Margins.Right.ToPoints() + 0.5);
            Assert.InRange(rect.X2, options.PageSetup.Margins.Left.ToPoints() - 0.5, options.PageSetup.Size.Width.ToPoints() - options.PageSetup.Margins.Right.ToPoints() + 0.5);
        });
    }

    [Fact]
    public void RowColumnHeadingLink_AlignsAnnotationWithRightAlignedText() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.H3("ColumnHead", OfficeAlignment.Right, linkUri: "https://evotec.xyz/right-heading", linkContents: "Right heading"))))))
            .ToBytes();

        string pdfText = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdfText));

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double headingStartX = FindWordStartX(page, "ColumnHead");
        double headingEndX = FindWordEndX(page, "ColumnHead");
        double expectedRightEdge = options.PageSetup.Size.Width.ToPoints() - options.PageSetup.Margins.Right.ToPoints();

        Assert.InRange(Math.Abs(expectedRightEdge - headingEndX), 0, 5);
        Assert.InRange(Math.Abs(headingStartX - rect.X1), 0, 2.5);
        Assert.InRange(Math.Abs(headingEndX - rect.X2), 0, 2.5);
    }

    [Fact]
    public void RowColumnHeadingLink_RendersLinkAnnotation() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.H3("Column heading", linkUri: "https://evotec.xyz/column-heading", linkContents: "Column heading metadata"))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rectangles = ExtractLinkRectangles(pdf);

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/column-heading)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Column heading metadata)"));
        var rect = Assert.Single(rectangles);
        Assert.True(rect.X2 > rect.X1, "Row-column heading link annotation rectangle must have positive width.");
        Assert.True(rect.Y2 > rect.Y1, "Row-column heading link annotation rectangle must have positive height.");
    }

    [Fact]
    public void RowColumnTableCellLinks_RenderTableCellLinkAnnotations() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.TextCell("Name"), PdfTableCell.TextCell("Url") },
                                    new[] { PdfTableCell.TextCell("OfficeIMO"), PdfTableCell.TextCell("Open", "https://evotec.xyz/row-column-table") }
                                }))))))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);

        Assert.Contains("/Annots [", pdf, StringComparison.Ordinal);
        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/S /URI"));
        Assert.Equal(1, CountOccurrences(pdf, "/URI (https://evotec.xyz/row-column-table)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Open)"));

        var rectangles = ExtractLinkRectangles(pdf);
        Assert.Single(rectangles);
        var rect = rectangles[0];
        Assert.True(rect.X2 > rect.X1, "Row-column table link annotation rectangle must have positive width.");
        Assert.True(rect.Y2 > rect.Y1, "Row-column table link annotation rectangle must have positive height.");
        Assert.InRange(rect.X1, 0, 612);
        Assert.InRange(rect.X2, 0, 612);
        Assert.InRange(rect.Y1, 0, 792);
        Assert.InRange(rect.Y2, 0, 792);
    }

    [Fact]
    public void TableImageCellWithoutTextPreservesItsLink() {
        const string uri = "https://example.test/linked-image";
        var size = global::OfficeIMO.OfficeLength.Points(20);
        var image = new PdfTableCellImage(PdfPngTestImages.CreateRgbPng(2, 2), size, size);
        var cell = PdfTableCell.WithImages(string.Empty, new[] { image }, linkUri: uri);

        byte[] bytes = PdfDocument.Create().Table(new[] { new[] { cell } }).ToBytes();

        using var pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        Assert.Single(page.GetImages());
        Assert.Empty(page.Letters);

        PdfLinkAnnotation link = Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations);
        Assert.Equal(uri, link.Uri);
        Assert.Equal(1, link.PageNumber);
        Assert.True(link.Width > 0 && link.Height > 0);
    }

    [Fact]
    public void Tables_DeclareRichCellRunFontsBeforeRendering() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11),
                // Font registration is measured at eleven points in both table routes.
                DefaultTableStyle = new PdfTableStyle { FontSize = global::OfficeIMO.OfficeLength.Points(11), HeaderFontSize = global::OfficeIMO.OfficeLength.Points(11) }
            })
            .Table(new[] {
                new[] {
                    PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Direct table Times", standardFont: PdfStandardFont.TimesRoman) })
                }
            }, style: PdfTableStyles.Light())
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] {
                                        PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Column table Courier", standardFont: PdfStandardFont.Courier) })
                                    }
                                }, new PdfTableOptions { Style = PdfTableStyles.Light() }))))))
            .ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        var expectedWords = new[] {
            (Text: "Direct", Font: "Times-Roman"),
            (Text: "table", Font: "Times-Roman"),
            (Text: "Times", Font: "Times-Roman"),
            (Text: "Column", Font: "Courier"),
            (Text: "table", Font: "Courier"),
            (Text: "Courier", Font: "Courier")
        };
        // Explicit run fonts retain their selected faces in a bold header.
        // Verify both complete painted runs, not just their font-name markers.
        Assert.Equal(expectedWords.Length, words.Length);
        for (int index = 0; index < expectedWords.Length; index++) {
            Assert.Equal(expectedWords[index].Text, words[index].Text);
            Assert.All(words[index].Letters, letter => {
                Assert.Equal(expectedWords[index].Font, letter.FontName);
                Assert.Equal(11D, letter.PointSize, precision: 6);
            });
        }
    }

    [Fact]
    public void Bookmark_RejectsInvalidNamesAndDuplicateNames() {
        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Bookmark(null!));

        Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create().Bookmark(" "));

        var duplicateException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Bookmark("Intro")
                .Paragraph(p => p.AddText("First target."))
                .Bookmark("Intro")
                .Paragraph(p => p.AddText("Second target."))
                .ToBytes());

        Assert.Contains("PDF bookmark names must be unique.", duplicateException.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void BookmarkLinks_RejectInvalidTargetsAndMissingBookmarks() {
        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddBookmarkLink("Jump", null!)));

        Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddBookmarkLink("Jump", " ")));

        Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddBookmarkLink("", "Intro")));

        Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddBookmarkLink("Jump", "Intro", contents: " ")));

        var missingTargetException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Paragraph(p => p.AddBookmarkLink("Jump to missing bookmark", "MissingBookmark"))
                .ToBytes());

        Assert.Contains("PDF bookmark link target 'MissingBookmark' was not found.", missingTargetException.Message, StringComparison.Ordinal);

        var missingHeadingTargetException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .H1("Jump to missing bookmark", linkDestinationName: "MissingHeadingBookmark")
                .ToBytes());

        Assert.Contains("PDF bookmark link target 'MissingHeadingBookmark' was not found.", missingHeadingTargetException.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Bookmark_RendersNamedDestinationNameTreeAndInspectorReadsIt() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Bookmark("Intro (A)")
            .H1("Intro")
            .Paragraph(p => p.AddText("Opening text."))
            .Bookmark("Details")
            .Paragraph(p => p.AddText("Details text."))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);

        Assert.Contains("/Names << /Dests ", pdf, StringComparison.Ordinal);
        Assert.Contains("(Intro \\(A\\))", pdf, StringComparison.Ordinal);
        Assert.Contains("(Details)", pdf, StringComparison.Ordinal);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.True(info.HasNamedDestinations);
        Assert.True(info.HasCatalogNameTrees);
        Assert.Equal(2, info.NamedDestinationCount);
        Assert.Contains("Intro (A)", info.NamedDestinationNames);
        Assert.Contains("Details", info.NamedDestinationNames);
        Assert.All(info.NamedDestinations, destination => {
            Assert.Equal(1, destination.PageNumber);
            Assert.NotNull(destination.DestinationTop);
            Assert.InRange(destination.DestinationTop!.Value, 0, 180);
        });
    }

    [Fact]
    public void BookmarkLink_RendersGoToAnnotationAndInspectorReadsTarget() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Paragraph(p => {
                p.AddText("See ");
                p.AddBookmarkLink("details", "Details", global::OfficeIMO.OfficeColor.FromRgb(20, 90, 180), contents: "Jump to details");
                p.AddText(".");
            })
            .Spacer(20)
            .Bookmark("Details")
            .H2("Details")
            .Paragraph(p => p.AddText("Destination text."))
            .ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        var rect = Assert.Single(ExtractLinkRectangles(pdf));

        Assert.Equal(1, CountOccurrences(pdf, "/Subtype /Link"));
        Assert.Equal(1, CountOccurrences(pdf, "/S /GoTo"));
        Assert.Equal(1, CountOccurrences(pdf, "/D (Details)"));
        Assert.Equal(1, CountOccurrences(pdf, "/Contents (Jump to details)"));
        Assert.DoesNotContain("/S /URI", pdf, StringComparison.Ordinal);
        Assert.True(rect.X2 > rect.X1, "Bookmark link annotation rectangle must have positive width.");
        Assert.True(rect.Y2 > rect.Y1, "Bookmark link annotation rectangle must have positive height.");

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfLinkAnnotation link = Assert.Single(info.LinkAnnotations);
        Assert.True(link.IsNamedDestinationLink);
        Assert.False(link.IsUriLink);
        Assert.Null(link.Uri);
        Assert.Equal("Details", link.DestinationName);
        Assert.Equal("Jump to details", link.Contents);
        Assert.Equal(new[] { "Details" }, info.LinkDestinationNames);
        Assert.Equal(0, info.LinkUriCount);
        Assert.Empty(info.LinkUris);
    }

    [Fact]
    public void RowColumnBookmark_RendersNamedDestinationAtColumnFlowPosition() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .Bookmark("ColumnStart")
                                .H3("Column heading")
                                .Paragraph(p => p.AddText("Column body.")))))))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfNamedDestination destination = Assert.Single(info.NamedDestinations);

        Assert.True(info.HasNamedDestinations);
        Assert.Equal("ColumnStart", destination.Name);
        Assert.Equal(1, destination.PageNumber);
        Assert.InRange(destination.DestinationTop!.Value, 149.5, 150.5);
    }

    [Fact]
    public void RowColumnBookmarkOnly_RendersZeroHeightNamedDestination() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Bookmark("InvisibleColumnAnchor"))))))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfNamedDestination destination = Assert.Single(info.NamedDestinations);

        Assert.Equal(1, info.PageCount);
        Assert.Equal("InvisibleColumnAnchor", destination.Name);
        Assert.Equal(1, destination.PageNumber);
        Assert.InRange(destination.DestinationTop!.Value, 149.5, 150.5);
    }

    [Fact]
    public void RowColumnConsecutiveBookmarksRetainEveryDestination() {
        const int bookmarkCount = 512;
        byte[] bytes = PdfDocument.Create()
            .Compose(document => document.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => {
                    for (int index = 0; index < bookmarkCount; index++)
                        column.Bookmark("Anchor-" + index.ToString(CultureInfo.InvariantCulture));
                    column.Paragraph(paragraph => paragraph.AddText("After anchors"));
                })))))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Equal(bookmarkCount, info.NamedDestinations.Count);
        Assert.Equal(1, info.PageCount);
        Assert.Contains("After anchors", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }


}
