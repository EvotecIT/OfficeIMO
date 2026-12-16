using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PositionedTableDoesNotAdvanceFollowingFlow(bool rowColumn) {
        double FollowingTextY(bool consumesVerticalFlow) {
            var style = PdfTableStyles.Minimal();
            style.HeaderRowCount = 0;
            style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(36) };
            style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(80) };
            style.ConsumesVerticalFlow = consumesVerticalFlow;
            PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            });
            if (rowColumn) {
                document.Compose(compose => compose.Page(page => page.Content(content => content.Row(row =>
                    row.PercentColumn(100, column => {
                        column.Table(new[] { new[] { "Floating" } }, new PdfTableOptions { Alignment = OfficeAlignment.Right, Style = style });
                        column.Paragraph(paragraph => paragraph.AddText("Following"));
                    })))));
            } else {
                document.Table(new[] { new[] { "Floating" } }, alignment: OfficeAlignment.Right, style: style);
                document.Paragraph(paragraph => paragraph.AddText("Following"));
            }
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
            return pdf.GetPage(1).Letters.First(letter => letter.Value == "F" && letter.BoundingBox.Left < 50).BoundingBox.Bottom;
        }

        double flowingY = FollowingTextY(consumesVerticalFlow: true);
        double floatingY = FollowingTextY(consumesVerticalFlow: false);

        Assert.True(floatingY > flowingY + 25, $"Expected positioned table to preserve flow cursor; flowing={flowingY}, floating={floatingY}.");
    }

    [Fact]
    public void PositionedColumnTableThatSpansPagesKeepsFollowingTextBelowLastRow() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.ConsumesVerticalFlow = false;
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(38), global::OfficeIMO.OfficeLength.Points(38), global::OfficeIMO.OfficeLength.Points(38), global::OfficeIMO.OfficeLength.Points(38), global::OfficeIMO.OfficeLength.Points(38) };
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            }
        });
        document.Compose(compose => compose.Page(page => page.Content(content => content.Row(row =>
            row.PercentColumn(100, column => {
                column.Table(new[] {
                    new[] { "R1" }, new[] { "R2" }, new[] { "R3" }, new[] { "R4" }, new[] { "R5" }
                }, new PdfTableOptions { Style = style });
                column.Paragraph(paragraph => paragraph.AddText("Following"));
            })))));

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.True(pdf.NumberOfPages > 1);
        var lastPageWords = pdf.GetPage(pdf.NumberOfPages).GetWords().ToList();
        double lastRowY = Assert.Single(lastPageWords, word => word.Text == "R5").BoundingBox.Bottom;
        double followingY = Assert.Single(lastPageWords, word => word.Text == "Following").BoundingBox.Bottom;
        Assert.True(followingY < lastRowY, $"Following text overlaps a continued positioned table: row={lastRowY}, text={followingY}.");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExactHeightTableRowsDoNotEmitClippedHiddenText(bool rowColumn) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(18) };
        PdfTableCell[][] rows = {
            new[] {
                PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Create("VisibleLine"),
                    PdfTextRun.LineBreak(),
                    PdfTextRun.Create("ClippedSecret")
                })
            }
        };

        PdfDocument document = PdfDocument.Create(options);
        if (rowColumn) {
            document.Compose(compose =>
                compose.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }

        byte[] bytes = document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));

        Assert.Contains("VisibleLine", text);
        Assert.DoesNotContain("ClippedSecret", text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NoWrapTableRunLinksStayInsideCellClip(bool rowColumn) {
        const string uri = "https://example.com/no-wrap";
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(80) };
        PdfTableCell[][] rows = {
            new[] {
                PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Link(new string('W', 256), uri)
                }).WithNoWrap()
            }
        };

        PdfDocument document = PdfDocument.Create(options);
        if (rowColumn) {
            document.Compose(compose =>
                compose.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }

        PdfLinkAnnotation link = Assert.Single(PdfInspector.Inspect(document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })).LinkAnnotations, annotation => annotation.Uri == uri);

        Assert.InRange(link.X1, 29.5D, 31D);
        Assert.InRange(link.X2, 30D, 112.5D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NoWrapTableParagraphTextDoesNotPaintAcrossAdjacentCells(bool rowColumn) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12)
        };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(60) };
        PdfTextRun[] runs = { PdfTextRun.Create(new string('M', 80)) };
        PdfTableCell[][] rows = {
            new[] {
                new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs) }, noWrap: true),
                PdfTableCell.TextCell(string.Empty)
            }
        };

        PdfDocument document = PdfDocument.Create(options);
        if (rowColumn) {
            document.Compose(compose =>
                compose.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        bool paintedInAdjacentCell = false;
        for (int y = 28; y < 55 && !paintedInAdjacentCell; y++) {
            for (int x = 96; x < 145; x++) {
                OfficeColor pixel = raster.GetPixel(x, y);
                if (pixel.A > 0 && pixel.R < 96 && pixel.G < 96 && pixel.B < 96) {
                    paintedInAdjacentCell = true;
                    break;
                }
            }
        }

        Assert.False(paintedInAdjacentCell, "No-wrap paragraph text must remain clipped before the adjacent table cell.");
    }

    [Fact]
    public void RightAlignedNoWrapTableParagraphRemainsVisibleInsideItsCell() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.MaxWidth = global::OfficeIMO.OfficeLength.Points(200);
        style.PreserveWidth = true;
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(125), global::OfficeIMO.OfficeLength.Points(75) };
        PdfTextRun[] label = { PdfTextRun.Create("Total Award Percent:") };
        PdfTableCell[][] rows = {
            new[] {
                new PdfTableCell(label, new[] { new PdfTableCellParagraph(label, alignment: OfficeAlignment.Right) }, noWrap: true),
                PdfTableCell.TextCell("6.00%")
            }
        };

        byte[] pdf = PdfDocument.Create(options).Table(rows, OfficeAlignment.Right, style).ToBytes();

        using PdfPigDocument parsed = PdfPigDocument.Open(pdf);
        Assert.Contains("Total Award Percent:", string.Concat(parsed.GetPages().Select(page => page.Text)), System.StringComparison.Ordinal);
    }
}
