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
    public void Table_RowSpanSkipsContinuationRowStripeFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.21, 0.31, 0.41);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Table(new[] {
                new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
            }, style: style)
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var stripe = Assert.Single(ExtractPaintedRectangles(content, "0.21 0.31 0.41 rg", "f"));

        Assert.InRange(stripe.X, 89, 91);
        Assert.InRange(stripe.W, 139, 141);
    }

    [Fact]
    public void RowColumnTable_RowSpanSkipsContinuationRowStripeFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.21, 0.31, 0.41);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                                    new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                                    new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
                                }, new PdfTableOptions { Style = style }))))))
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var stripe = Assert.Single(ExtractPaintedRectangles(content, "0.21 0.31 0.41 rg", "f"));

        Assert.InRange(stripe.X, 74, 76);
        Assert.InRange(stripe.W, 89, 91);
    }

    [Fact]
    public void Table_RowSpanSkipsContinuationBodyColumnFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };
        style.BodyColumnFills = new List<global::OfficeIMO.OfficeColor?> {
            global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Table(new[] {
                new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
            }, style: style)
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var fills = ExtractPaintedRectangles(content, "0.11 0.22 0.33 rg", "f");

        Assert.Equal(2, fills.Count);
        Assert.All(fills, fill => {
            Assert.InRange(fill.X, 29, 31);
            Assert.InRange(fill.W, 59, 61);
        });
    }

    [Fact]
    public void RowColumnTable_RowSpanSkipsContinuationBodyColumnFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45) };
        style.BodyColumnFills = new List<global::OfficeIMO.OfficeColor?> {
            global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                                    new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                                    new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
                                }, new PdfTableOptions { Style = style }))))))
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var fills = ExtractPaintedRectangles(content, "0.11 0.22 0.33 rg", "f");

        Assert.Equal(2, fills.Count);
        Assert.All(fills, fill => {
            Assert.InRange(fill.X, 29, 31);
            Assert.InRange(fill.W, 44, 46);
        });
    }

    [Fact]
    public void Table_ColumnSpanSkipsContinuationBodyColumnFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };
        style.BodyColumnFills = new List<global::OfficeIMO.OfficeColor?> {
            null,
            global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Table(new[] {
                new[] { PdfTableCell.Span("Group", 2), PdfTableCell.TextCell("B1") },
                new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2"), PdfTableCell.TextCell("C2") }
            }, style: style)
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var fill = Assert.Single(ExtractPaintedRectangles(content, "0.11 0.22 0.33 rg", "f"));

        Assert.InRange(fill.X, 89, 91);
        Assert.InRange(fill.W, 69, 71);
    }

    [Fact]
    public void RowColumnTable_ColumnSpanSkipsContinuationBodyColumnFillAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45) };
        style.BodyColumnFills = new List<global::OfficeIMO.OfficeColor?> {
            null,
            global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.Span("Group", 2), PdfTableCell.TextCell("B1") },
                                    new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2"), PdfTableCell.TextCell("C2") }
                                }, new PdfTableOptions { Style = style }))))))
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var fill = Assert.Single(ExtractPaintedRectangles(content, "0.11 0.22 0.33 rg", "f"));

        Assert.InRange(fill.X, 74, 76);
        Assert.InRange(fill.W, 44, 46);
    }

    [Fact]
    public void Table_RowSpanSkipsInternalRowSeparatorAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.RowSeparatorColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.12, 0.34, 0.56);
        style.RowSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0.6);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Table(new[] {
                new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
            }, style: style)
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var separators = ExtractStrokedLineSegments(content, "0.12 0.34 0.56 RG");
        var partial = Assert.Single(separators, segment => segment.X1 > 88 && segment.X1 < 92 && segment.X2 > 228 && segment.X2 < 232);

        Assert.Contains(separators, segment => segment.X1 > 28 && segment.X1 < 32 && segment.X2 > 228 && segment.X2 < 232);
        Assert.DoesNotContain(separators, segment => Math.Abs(segment.Y1 - partial.Y1) < 0.01 && segment.X1 > 28 && segment.X1 < 32);
    }

    [Fact]
    public void RowColumnTable_RowSpanSkipsInternalRowSeparatorAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.RowSeparatorColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.12, 0.34, 0.56);
        style.RowSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0.6);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                                    new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") },
                                    new[] { PdfTableCell.TextCell("C0"), PdfTableCell.TextCell("C1"), PdfTableCell.TextCell("C2") }
                                }, new PdfTableOptions { Style = style }))))))
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var separators = ExtractStrokedLineSegments(content, "0.12 0.34 0.56 RG");
        var partial = Assert.Single(separators, segment => segment.X1 > 73 && segment.X1 < 77 && segment.X2 > 163 && segment.X2 < 167);

        Assert.Contains(separators, segment => segment.X1 > 28 && segment.X1 < 32 && segment.X2 > 163 && segment.X2 < 167);
        Assert.DoesNotContain(separators, segment => Math.Abs(segment.Y1 - partial.Y1) < 0.01 && segment.X1 > 28 && segment.X1 < 32);
    }

    [Fact]
    public void Table_RowSpanSkipsInternalBorderLineAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.12, 0.34, 0.56);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.6);
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Table(new[] {
                new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") }
            }, style: style)
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var horizontalBorders = ExtractStrokedLineSegments(content, "0.12 0.34 0.56 RG")
            .Where(segment => Math.Abs(segment.Y1 - segment.Y2) < 0.01)
            .ToList();
        var partials = horizontalBorders
            .Where(segment => segment.X1 > 88 && segment.X1 < 92 && segment.X2 > 228 && segment.X2 < 232)
            .ToList();

        Assert.NotEmpty(partials);
        Assert.Contains(horizontalBorders, segment => segment.X1 > 28 && segment.X1 < 32 && segment.X2 > 228 && segment.X2 < 232);
        Assert.DoesNotContain(horizontalBorders, segment => Math.Abs(segment.Y1 - partials[0].Y1) < 0.01 && segment.X1 > 28 && segment.X1 < 32);
        Assert.DoesNotContain(" re S", content);
    }

    [Fact]
    public void RowColumnTable_RowSpanSkipsInternalBorderLineAcrossMergedCell() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.BorderColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.12, 0.34, 0.56);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.6);
        style.RowSeparatorColor = null;
        style.HeaderFill = null;
        style.BandedRowFill = null;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(24);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45), global::OfficeIMO.OfficeLength.Points(45) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column =>
                                column.Table(new[] {
                                    new[] { PdfTableCell.Merge("Group", rowSpan: 2), PdfTableCell.TextCell("A1"), PdfTableCell.TextCell("B1") },
                                    new[] { PdfTableCell.TextCell("A2"), PdfTableCell.TextCell("B2") }
                                }, new PdfTableOptions { Style = style }))))))
            .ToBytes();

        string content = string.Join("\n", GetPageContentStreams(bytes, 1));
        var horizontalBorders = ExtractStrokedLineSegments(content, "0.12 0.34 0.56 RG")
            .Where(segment => Math.Abs(segment.Y1 - segment.Y2) < 0.01)
            .ToList();
        var partials = horizontalBorders
            .Where(segment => segment.X1 > 73 && segment.X1 < 77 && segment.X2 > 163 && segment.X2 < 167)
            .ToList();

        Assert.NotEmpty(partials);
        Assert.Contains(horizontalBorders, segment => segment.X1 > 28 && segment.X1 < 32 && segment.X2 > 163 && segment.X2 < 167);
        Assert.DoesNotContain(horizontalBorders, segment => Math.Abs(segment.Y1 - partials[0].Y1) < 0.01 && segment.X1 > 28 && segment.X1 < 32);
        Assert.DoesNotContain(" re S", content);
    }



}
