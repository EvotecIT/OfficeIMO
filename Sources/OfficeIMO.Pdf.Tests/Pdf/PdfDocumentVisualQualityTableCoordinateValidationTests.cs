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
    public void Table_RejectsOutOfRangeCellFillCoordinates() {
        var style = PdfTableStyles.Minimal();
        style.CellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
            [(2, 0)] = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D)
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table cell fill coordinates must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnTable_RejectsOutOfRangeCellBorderCoordinates() {
        var style = PdfTableStyles.Minimal();
        style.CellBorders = new Dictionary<(int Row, int Column), PdfCellBorder> {
            [(0, 2)] = new PdfCellBorder()
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Compose(document =>
                    document.Page(page =>
                        page.Content(content =>
                            content.Row(row =>
                                row.PercentColumn(100, column =>
                                    column.Table(new[] {
                                        new[] { "A", "B" },
                                        new[] { "1", "2" }
                                    }, new PdfTableOptions { Style = style }))))))
                .ToBytes());

        Assert.Contains("Table cell border coordinates must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ParagraphKeepWithNext_RejectsFollowingTableWithOutOfRangeCellFillCoordinates() {
        var style = PdfTableStyles.Minimal();
        style.CellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
            [(0, 2)] = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D)
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Paragraph(p => p.AddText("KeepWithNextPrelude"), style: new PdfParagraphStyle {
                    KeepWithNext = true
                })
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table cell fill coordinates must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Table_RejectsOutOfRangeRowMinimumHeights() {
        var style = PdfTableStyles.Minimal();
        style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { null, null, global::OfficeIMO.OfficeLength.Points(24) };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table row minimum heights must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Table_RejectsOutOfRangeRowBreakPolicies() {
        var style = PdfTableStyles.Minimal();
        style.RowAllowBreakAcrossPages = new List<bool?> {
            null,
            null,
            false
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table row break policies must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Table_RejectsOutOfRangeBodyColumnFill() {
        var style = PdfTableStyles.Minimal();
        style.BodyColumnFills = new List<global::OfficeIMO.OfficeColor?> {
            null,
            null,
            global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D)
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table body column fills must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Table_IgnoresCellFillCoordinatesCoveredByColumnSpan() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
            [(0, 1)] = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D)
        };

        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { PdfTableCell.Span("A+B", 2), PdfTableCell.TextCell("C") },
                new[] { PdfTableCell.TextCell("1"), PdfTableCell.TextCell("2"), PdfTableCell.TextCell("3") }
            }, style: style)
            .ToBytes();

        Assert.StartsWith("%PDF", Encoding.ASCII.GetString(bytes));
    }

    [Fact]
    public void Table_IgnoresCellAlignmentCoordinatesCoveredByRowSpan() {
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> {
            [(1, 0)] = OfficeAlignment.Right
        };

        byte[] bytes = PdfDocument.Create()
            .Table(new[] {
                new[] { PdfTableCell.Merge("A", rowSpan: 2), PdfTableCell.TextCell("B") },
                new[] { PdfTableCell.TextCell("C") }
            }, style: style)
            .ToBytes();

        Assert.StartsWith("%PDF", Encoding.ASCII.GetString(bytes));
    }

    [Fact]
    public void Table_RejectsOutOfRangeColumnAlignment() {
        var style = PdfTableStyles.Minimal();
        style.Alignments = new List<OfficeAlignment> {
            OfficeAlignment.Left,
            OfficeAlignment.Right,
            OfficeAlignment.Center
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table column alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnTable_RejectsOutOfRangeColumnAlignment() {
        var style = PdfTableStyles.Minimal();
        style.Alignments = new List<OfficeAlignment> {
            OfficeAlignment.Left,
            OfficeAlignment.Right,
            OfficeAlignment.Center
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Compose(document =>
                    document.Page(page =>
                        page.Content(content =>
                            content.Row(row =>
                                row.PercentColumn(100, column =>
                                    column.Table(new[] {
                                        new[] { "A", "B" },
                                        new[] { "1", "2" }
                                    }, new PdfTableOptions { Style = style }))))))
                .ToBytes());

        Assert.Contains("Table column alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ParagraphKeepWithNext_RejectsFollowingTableWithOutOfRangeColumnAlignment() {
        var style = PdfTableStyles.Minimal();
        style.Alignments = new List<OfficeAlignment> {
            OfficeAlignment.Left,
            OfficeAlignment.Right,
            OfficeAlignment.Center
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Paragraph(p => p.AddText("KeepWithNextPrelude"), style: new PdfParagraphStyle {
                    KeepWithNext = true
                })
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table column alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Table_RejectsOutOfRangeVerticalAlignment() {
        var style = PdfTableStyles.Minimal();
        style.VerticalAlignments = new List<OfficeTextVerticalAlignment> {
            OfficeTextVerticalAlignment.Top,
            OfficeTextVerticalAlignment.Center,
            OfficeTextVerticalAlignment.Bottom
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table vertical alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnTable_RejectsOutOfRangeVerticalAlignment() {
        var style = PdfTableStyles.Minimal();
        style.VerticalAlignments = new List<OfficeTextVerticalAlignment> {
            OfficeTextVerticalAlignment.Top,
            OfficeTextVerticalAlignment.Center,
            OfficeTextVerticalAlignment.Bottom
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Compose(document =>
                    document.Page(page =>
                        page.Content(content =>
                            content.Row(row =>
                                row.PercentColumn(100, column =>
                                    column.Table(new[] {
                                        new[] { "A", "B" },
                                        new[] { "1", "2" }
                                    }, new PdfTableOptions { Style = style }))))))
                .ToBytes());

        Assert.Contains("Table vertical alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ParagraphKeepWithNext_RejectsFollowingTableWithOutOfRangeVerticalAlignment() {
        var style = PdfTableStyles.Minimal();
        style.VerticalAlignments = new List<OfficeTextVerticalAlignment> {
            OfficeTextVerticalAlignment.Top,
            OfficeTextVerticalAlignment.Center,
            OfficeTextVerticalAlignment.Bottom
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Paragraph(p => p.AddText("KeepWithNextPrelude"), style: new PdfParagraphStyle {
                    KeepWithNext = true
                })
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table vertical alignments must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnTable_RejectsOutOfRangeColumnWidthWeight() {
        var style = PdfTableStyles.Minimal();
        style.ColumnWidthWeights = new List<double> {
            1,
            1,
            1
        };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Compose(document =>
                    document.Page(page =>
                        page.Content(content =>
                            content.Row(row =>
                                row.PercentColumn(100, column =>
                                    column.Table(new[] {
                                        new[] { "A", "B" },
                                        new[] { "1", "2" }
                                    }, new PdfTableOptions { Style = style }))))))
                .ToBytes());

        Assert.Contains("Table column width weights must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ParagraphKeepWithNext_RejectsFollowingTableWithOutOfRangeFixedColumnWidth() {
        var style = PdfTableStyles.Minimal();
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { null, null, global::OfficeIMO.OfficeLength.Points(42) };

        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Paragraph(p => p.AddText("KeepWithNextPrelude"), style: new PdfParagraphStyle {
                    KeepWithNext = true
                })
                .Table(new[] {
                    new[] { "A", "B" },
                    new[] { "1", "2" }
                }, style: style)
                .ToBytes());

        Assert.Contains("Table fixed column widths must fit inside the table grid.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TableCell_RejectsInvalidLinkUri() {
        var exception = Assert.Throws<ArgumentException>(() =>
            PdfTableCell.TextCell("Invalid", "bad\u0001uri"));

        Assert.Equal("linkUri", exception.ParamName);
        Assert.Contains("Parameter 'linkUri' must be an absolute URI or a relative URI action target.", exception.Message, StringComparison.Ordinal);
    }


}
