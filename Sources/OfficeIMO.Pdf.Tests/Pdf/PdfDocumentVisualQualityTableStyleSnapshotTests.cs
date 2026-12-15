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
    public void TableStyle_AlignmentListsSnapshotAssignedCollections() {
        var horizontal = new List<OfficeAlignment> { OfficeAlignment.Left, OfficeAlignment.Center };
        var vertical = new List<OfficeTextVerticalAlignment> { OfficeTextVerticalAlignment.Top, OfficeTextVerticalAlignment.Center };
        var cellHorizontal = new Dictionary<(int Row, int Column), OfficeAlignment> {
            [(1, 1)] = OfficeAlignment.Right
        };
        var cellVertical = new Dictionary<(int Row, int Column), OfficeTextVerticalAlignment> {
            [(1, 1)] = OfficeTextVerticalAlignment.Bottom
        };
        var style = PdfTableStyles.Minimal();

        style.Alignments = horizontal;
        style.VerticalAlignments = vertical;
        style.CellAlignments = cellHorizontal;
        style.CellVerticalAlignments = cellVertical;

        horizontal[0] = OfficeAlignment.Right;
        vertical[0] = OfficeTextVerticalAlignment.Bottom;
        cellHorizontal[(1, 1)] = OfficeAlignment.Center;
        cellVertical[(1, 1)] = OfficeTextVerticalAlignment.Center;

        Assert.NotNull(style.Alignments);
        Assert.NotNull(style.VerticalAlignments);
        Assert.NotNull(style.CellAlignments);
        Assert.NotNull(style.CellVerticalAlignments);
        Assert.Equal(OfficeAlignment.Left, style.Alignments![0]);
        Assert.Equal(OfficeTextVerticalAlignment.Top, style.VerticalAlignments![0]);
        Assert.Equal(OfficeAlignment.Right, style.CellAlignments![(1, 1)]);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, style.CellVerticalAlignments![(1, 1)]);
    }

    [Fact]
    public void TableStyle_ColumnSizingListsSnapshotAssignedCollections() {
        var fixedWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), null };
        var minWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(40), null };
        var maxWidths = new List<global::OfficeIMO.OfficeLength?> { null, global::OfficeIMO.OfficeLength.Points(120) };
        var weights = new List<double> { 1, 2 };
        var rowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(18), null, global::OfficeIMO.OfficeLength.Points(36) };
        var rowBreakPolicies = new List<bool?> { false, null, true };
        var style = PdfTableStyles.Minimal();

        style.ColumnWidths = fixedWidths;
        style.ColumnMinWidths = minWidths;
        style.ColumnMaxWidths = maxWidths;
        style.ColumnWidthWeights = weights;
        style.RowMinHeights = rowMinHeights;
        style.RowAllowBreakAcrossPages = rowBreakPolicies;

        fixedWidths[0] = global::OfficeIMO.OfficeLength.Points(10);
        minWidths[0] = global::OfficeIMO.OfficeLength.Points(10);
        maxWidths[1] = global::OfficeIMO.OfficeLength.Points(10);
        weights[1] = 10;
        rowMinHeights[0] = global::OfficeIMO.OfficeLength.Points(99);
        rowBreakPolicies[0] = true;

        Assert.NotNull(style.ColumnWidths);
        Assert.NotNull(style.ColumnMinWidths);
        Assert.NotNull(style.ColumnMaxWidths);
        Assert.NotNull(style.ColumnWidthWeights);
        Assert.NotNull(style.RowMinHeights);
        Assert.NotNull(style.RowAllowBreakAcrossPages);
        Assert.Equal(60, style.ColumnWidths![0]?.ToPoints());
        Assert.Equal(40, style.ColumnMinWidths![0]?.ToPoints());
        Assert.Equal(120, style.ColumnMaxWidths![1]?.ToPoints());
        Assert.Equal(2, style.ColumnWidthWeights![1]);
        Assert.Equal(18, style.RowMinHeights![0]?.ToPoints());
        Assert.Null(style.RowMinHeights![1]?.ToPoints());
        Assert.Equal(36, style.RowMinHeights![2]?.ToPoints());
        Assert.False(style.RowAllowBreakAcrossPages![0]);
        Assert.Null(style.RowAllowBreakAcrossPages![1]);
        Assert.True(style.RowAllowBreakAcrossPages![2]);
    }

    [Fact]
    public void TableStyle_FillAndBorderCollectionsSnapshotAssignedValues() {
        var columnFills = new List<global::OfficeIMO.OfficeColor?> { global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D), global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.9D, 0.9D) };
        var cellFills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
            [(1, 1)] = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1, 0.2, 0.3)
        };
        var cellDataBar = new PdfCellDataBar {
            Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4),
            Ratio = 0.25
        };
        var cellDataBars = new Dictionary<(int Row, int Column), PdfCellDataBar> {
            [(1, 1)] = cellDataBar
        };
        var cellIcon = new PdfCellIcon {
            Kind = PdfCellIconKind.Circle,
            Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.25, 0.35, 0.45),
            Size = global::OfficeIMO.OfficeLength.Points(9),
            OffsetX = global::OfficeIMO.OfficeLength.Points(1.25),
            OffsetY = global::OfficeIMO.OfficeLength.Points(-0.5)
        };
        var cellIcons = new Dictionary<(int Row, int Column), PdfCellIcon> {
            [(1, 1)] = cellIcon
        };
        var cellBorder = new PdfCellBorder {
            Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.4, 0.5, 0.6),
            Width = global::OfficeIMO.OfficeLength.Points(1.25),
            DashStyle = OfficeStrokeDashStyle.Dash,
            LineStyle = PdfCellBorderLineStyle.TwoLine,
            Left = false,
            DiagonalUp = true,
            DiagonalUpBorder = new PdfCellBorderSide {
                Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33),
                Width = global::OfficeIMO.OfficeLength.Points(1.75),
                LineStyle = PdfCellBorderLineStyle.TwoLine
            },
            TopBorder = new PdfCellBorderSide {
                Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.7, 0.8, 0.9),
                Width = global::OfficeIMO.OfficeLength.Points(2.25),
                DashStyle = OfficeStrokeDashStyle.Dot,
                LineStyle = PdfCellBorderLineStyle.TwoLine
            }
        };
        var cellBorders = new Dictionary<(int Row, int Column), PdfCellBorder> {
            [(1, 1)] = cellBorder
        };
        var cellPadding = new PdfCellPadding {
            Left = global::OfficeIMO.OfficeLength.Points(7),
            Right = global::OfficeIMO.OfficeLength.Points(8),
            Top = global::OfficeIMO.OfficeLength.Points(9),
            Bottom = global::OfficeIMO.OfficeLength.Points(10)
        };
        var cellPaddings = new Dictionary<(int Row, int Column), PdfCellPadding> {
            [(1, 1)] = cellPadding
        };
        var style = PdfTableStyles.Minimal();

        style.BodyColumnFills = columnFills;
        style.CellFills = cellFills;
        style.CellDataBars = cellDataBars;
        style.CellIcons = cellIcons;
        style.CellBorders = cellBorders;
        style.CellPaddings = cellPaddings;

        columnFills[0] = global::OfficeIMO.OfficeColor.White;
        cellFills[(1, 1)] = global::OfficeIMO.OfficeColor.Black;
        cellDataBar.Ratio = 0.75;
        cellDataBar.Color = global::OfficeIMO.OfficeColor.Black;
        cellIcon.Kind = PdfCellIconKind.Diamond;
        cellIcon.Color = global::OfficeIMO.OfficeColor.Black;
        cellIcon.Size = global::OfficeIMO.OfficeLength.Points(12);
        cellIcon.OffsetX = global::OfficeIMO.OfficeLength.Points(3);
        cellIcon.OffsetY = global::OfficeIMO.OfficeLength.Points(4);
        cellBorder.Width = global::OfficeIMO.OfficeLength.Points(4);
        cellBorder.LineStyle = PdfCellBorderLineStyle.Standard;
        cellBorder.Left = true;
        cellBorder.DiagonalUp = false;
        cellBorder.TopBorder = new PdfCellBorderSide {
            Color = global::OfficeIMO.OfficeColor.Black,
            Width = global::OfficeIMO.OfficeLength.Points(5)
        };
        cellPadding.Left = global::OfficeIMO.OfficeLength.Points(30);
        cellPadding.Top = global::OfficeIMO.OfficeLength.Points(31);

        Assert.NotNull(style.BodyColumnFills);
        Assert.NotNull(style.CellFills);
        Assert.NotNull(style.CellDataBars);
        Assert.NotNull(style.CellIcons);
        Assert.NotNull(style.CellBorders);
        Assert.NotNull(style.CellPaddings);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D), style.BodyColumnFills![0]);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1, 0.2, 0.3), style.CellFills![(1, 1)]);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4), style.CellDataBars![(1, 1)].Color);
        Assert.Equal(0.25, style.CellDataBars![(1, 1)].Ratio);
        Assert.Equal(PdfCellIconKind.Circle, style.CellIcons![(1, 1)].Kind);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.25, 0.35, 0.45), style.CellIcons![(1, 1)].Color);
        Assert.Equal(9, style.CellIcons![(1, 1)].Size.ToPoints());
        Assert.Equal(1.25, style.CellIcons![(1, 1)].OffsetX.ToPoints());
        Assert.Equal(-0.5, style.CellIcons![(1, 1)].OffsetY.ToPoints());
        Assert.Equal(1.25, style.CellBorders![(1, 1)].Width.ToPoints());
        Assert.Equal(OfficeStrokeDashStyle.Dash, style.CellBorders![(1, 1)].DashStyle);
        Assert.Equal(PdfCellBorderLineStyle.TwoLine, style.CellBorders![(1, 1)].LineStyle);
        Assert.False(style.CellBorders![(1, 1)].Left);
        Assert.True(style.CellBorders![(1, 1)].DiagonalUp);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.11, 0.22, 0.33), style.CellBorders![(1, 1)].DiagonalUpBorder!.Color);
        Assert.Equal(1.75, style.CellBorders![(1, 1)].DiagonalUpBorder!.Width.ToPoints());
        Assert.Equal(PdfCellBorderLineStyle.TwoLine, style.CellBorders![(1, 1)].DiagonalUpBorder!.LineStyle);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.7, 0.8, 0.9), style.CellBorders![(1, 1)].TopBorder!.Color);
        Assert.Equal(2.25, style.CellBorders![(1, 1)].TopBorder!.Width.ToPoints());
        Assert.Equal(OfficeStrokeDashStyle.Dot, style.CellBorders![(1, 1)].TopBorder!.DashStyle);
        Assert.Equal(PdfCellBorderLineStyle.TwoLine, style.CellBorders![(1, 1)].TopBorder!.LineStyle);
        Assert.Equal(7, style.CellPaddings![(1, 1)].Left?.ToPoints());
        Assert.Equal(8, style.CellPaddings![(1, 1)].Right?.ToPoints());
        Assert.Equal(9, style.CellPaddings![(1, 1)].Top?.ToPoints());
        Assert.Equal(10, style.CellPaddings![(1, 1)].Bottom?.ToPoints());
    }

    [Fact]
    public void TableStyle_TypographySettingsSurviveClone() {
        var style = PdfTableStyles.Minimal();
        style.FontSize = global::OfficeIMO.OfficeLength.Points(8);
        style.LineHeight = 1.6;
        style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(12);
        style.FooterFontSize = global::OfficeIMO.OfficeLength.Points(10);
        style.HeaderBold = false;
        style.FooterBold = false;
        style.KeepTogether = true;
        style.KeepWithNext = true;
        style.AllowRowBreakAcrossPages = false;
        style.MaxWidth = global::OfficeIMO.OfficeLength.Points(180);
        style.IndentStart = global::OfficeIMO.OfficeLength.Points(24);
        style.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(-12);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(7);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(8);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(9);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(10);
        style.CellPaddings = new Dictionary<(int Row, int Column), PdfCellPadding> {
            [(0, 0)] = new PdfCellPadding { Left = global::OfficeIMO.OfficeLength.Points(12), Top = global::OfficeIMO.OfficeLength.Points(13) }
        };
        style.CellDataBars = new Dictionary<(int Row, int Column), PdfCellDataBar> {
            [(0, 0)] = new PdfCellDataBar {
                Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4),
                Ratio = 0.5
            }
        };
        style.CellIcons = new Dictionary<(int Row, int Column), PdfCellIcon> {
            [(0, 0)] = new PdfCellIcon {
                Kind = PdfCellIconKind.Diamond,
                Color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4),
                Size = global::OfficeIMO.OfficeLength.Points(9),
                OffsetX = global::OfficeIMO.OfficeLength.Points(1.25),
                OffsetY = global::OfficeIMO.OfficeLength.Points(-0.5)
            }
        };
        style.CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> {
            [(0, 0)] = OfficeAlignment.Right
        };
        style.CellVerticalAlignments = new Dictionary<(int Row, int Column), OfficeTextVerticalAlignment> {
            [(0, 0)] = OfficeTextVerticalAlignment.Bottom
        };
        style.CellSpacing = global::OfficeIMO.OfficeLength.Points(11);
        style.PreferredWidth = global::OfficeIMO.OfficeLength.Points(160);
        style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(16), null, global::OfficeIMO.OfficeLength.Points(48) };
        style.RowAllowBreakAcrossPages = new List<bool?> { false, null, true };

        PdfTableStyle clone = style.Clone();

        Assert.Equal(8, clone.FontSize?.ToPoints());
        Assert.Equal(1.6, clone.LineHeight);
        Assert.Equal(12, clone.HeaderFontSize?.ToPoints());
        Assert.Equal(10, clone.FooterFontSize?.ToPoints());
        Assert.False(clone.HeaderBold);
        Assert.False(clone.FooterBold);
        Assert.True(clone.KeepTogether);
        Assert.True(clone.KeepWithNext);
        Assert.False(clone.AllowRowBreakAcrossPages);
        Assert.Equal(160, clone.PreferredWidth?.ToPoints());
        Assert.Equal(180, clone.MaxWidth?.ToPoints());
        Assert.Equal(24, clone.IndentStart.ToPoints());
        Assert.Equal(-12, clone.HorizontalOffset.ToPoints());
        Assert.Equal(7, clone.CellPaddingLeft?.ToPoints());
        Assert.Equal(8, clone.CellPaddingRight?.ToPoints());
        Assert.Equal(9, clone.CellPaddingTop?.ToPoints());
        Assert.Equal(10, clone.CellPaddingBottom?.ToPoints());
        Assert.NotNull(clone.CellPaddings);
        Assert.Equal(12, clone.CellPaddings![(0, 0)].Left?.ToPoints());
        Assert.Equal(13, clone.CellPaddings![(0, 0)].Top?.ToPoints());
        Assert.NotNull(clone.CellDataBars);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4), clone.CellDataBars![(0, 0)].Color);
        Assert.Equal(0.5, clone.CellDataBars![(0, 0)].Ratio);
        Assert.NotNull(clone.CellIcons);
        Assert.Equal(PdfCellIconKind.Diamond, clone.CellIcons![(0, 0)].Kind);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4), clone.CellIcons![(0, 0)].Color);
        Assert.Equal(9, clone.CellIcons![(0, 0)].Size.ToPoints());
        Assert.Equal(1.25, clone.CellIcons![(0, 0)].OffsetX.ToPoints());
        Assert.Equal(-0.5, clone.CellIcons![(0, 0)].OffsetY.ToPoints());
        Assert.NotNull(clone.CellAlignments);
        Assert.NotNull(clone.CellVerticalAlignments);
        Assert.Equal(OfficeAlignment.Right, clone.CellAlignments![(0, 0)]);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, clone.CellVerticalAlignments![(0, 0)]);
        Assert.Equal(11, clone.CellSpacing.ToPoints());
        Assert.NotNull(clone.RowMinHeights);
        Assert.Equal(16, clone.RowMinHeights![0]?.ToPoints());
        Assert.Null(clone.RowMinHeights![1]?.ToPoints());
        Assert.Equal(48, clone.RowMinHeights![2]?.ToPoints());
        Assert.NotNull(clone.RowAllowBreakAcrossPages);
        Assert.False(clone.RowAllowBreakAcrossPages![0]);
        Assert.Null(clone.RowAllowBreakAcrossPages![1]);
        Assert.True(clone.RowAllowBreakAcrossPages![2]);
    }


}
