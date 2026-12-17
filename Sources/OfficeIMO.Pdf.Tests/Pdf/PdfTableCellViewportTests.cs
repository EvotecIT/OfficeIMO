using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfTableCellViewportTests {
    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Data_bar_uses_the_unsplit_width_and_is_clipped_at_the_fragment_edge(string mode) {
        var left = new PdfTableCell(string.Empty).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        var right = new PdfTableCell(string.Empty).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), offsetX: global::OfficeIMO.OfficeLength.Points(100)));
        void Configure(PdfTableStyle style) => style.CellDataBars = new Dictionary<(int, int), PdfCellDataBar> {
            [(0, 0)] = new PdfCellDataBar { Color = global::OfficeIMO.OfficeColor.FromRgb(0, 255, 0), Ratio = 0.5 }
        };
        string first = PdfTestContentText.ReadDecoded(Render(mode, left, OfficeTextVerticalAlignment.Top, Configure));
        string second = PdfTestContentText.ReadDecoded(Render(mode, right, OfficeTextVerticalAlignment.Top, Configure));
        Assert.Contains("24 132 100 24 re f", first);
        Assert.DoesNotContain("0 1 0 rg", second);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Icon_alignment_can_differ_from_text_and_stays_in_the_original_fragment(string mode) {
        var left = new PdfTableCell("99").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        var right = new PdfTableCell("99").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), offsetX: global::OfficeIMO.OfficeLength.Points(100)));
        var icon = new PdfCellIcon { Color = global::OfficeIMO.OfficeColor.FromRgb(0, 255, 0), HorizontalAlignment = OfficeHorizontalAlignment.Left };
        void Configure(PdfTableStyle style) {
            style.CellAlignments = new Dictionary<(int, int), OfficeAlignment> { [(0, 0)] = OfficeAlignment.Right };
            style.CellIcons = new Dictionary<(int, int), PdfCellIcon> { [(0, 0)] = icon };
        }
        byte[] first = Render(mode, left, OfficeTextVerticalAlignment.Top, Configure);
        byte[] second = Render(mode, right, OfficeTextVerticalAlignment.Top, Configure);
        Assert.Contains("0 1 0 rg", PdfTestContentText.ReadDecoded(first));
        Assert.DoesNotContain("0 1 0 rg", PdfTestContentText.ReadDecoded(second));
        using PdfPigDocument firstPdf = PdfPigDocument.Open(first);
        using PdfPigDocument secondPdf = PdfPigDocument.Open(second);
        Assert.DoesNotContain("99", firstPdf.GetPage(1).Text);
        Assert.Contains("99", secondPdf.GetPage(1).Text);
        Assert.Equal(OfficeHorizontalAlignment.Left, icon.Clone().HorizontalAlignment);
        Assert.Throws<ArgumentOutOfRangeException>(() => icon.HorizontalAlignment = (OfficeHorizontalAlignment)99);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    public void Oversized_viewport_row_rejects_implicit_splitting_that_would_repeat_its_geometry(string mode) {
        var cell = new PdfTableCell("Fragment").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        var adjacent = new PdfTableCell(string.Join("\n", Enumerable.Repeat("Long neighbour", 40)));
        ArgumentException error = Assert.Throws<ArgumentException>(() => Render(mode, cell, OfficeTextVerticalAlignment.Top, style => {
            style.FixedRowHeights = null;
            style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80) };
            style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(24) };
        }, adjacent));
        Assert.Contains("viewport", error.Message);
    }
    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Wrapped_middle_aligned_text_keeps_its_line_assignment_across_fragments(string mode) {
        const string text = "First\nSecond\nThird\nFourth";
        var upper = new PdfTableCell(text).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(50)));
        var lower = new PdfTableCell(text).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(50), offsetY: global::OfficeIMO.OfficeLength.Points(50)));
        using PdfPigDocument first = PdfPigDocument.Open(Render(mode, upper, OfficeTextVerticalAlignment.Center,
            style => style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(50) }));
        using PdfPigDocument second = PdfPigDocument.Open(Render(mode, lower, OfficeTextVerticalAlignment.Center,
            style => style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(50) }));
        Assert.Contains("First", first.GetPage(1).Text);
        Assert.Contains("Second", first.GetPage(1).Text);
        Assert.DoesNotContain("Third", first.GetPage(1).Text);
        Assert.DoesNotContain("Fourth", first.GetPage(1).Text);
        Assert.Contains("Third", second.GetPage(1).Text);
        Assert.Contains("Fourth", second.GetPage(1).Text);
        Assert.DoesNotContain("First", second.GetPage(1).Text);
        Assert.DoesNotContain("Second", second.GetPage(1).Text);
    }
    [Theory]
    [InlineData("flow", false)]
    [InlineData("column", false)]
    [InlineData("canvas", false)]
    [InlineData("flow", true)]
    [InlineData("column", true)]
    [InlineData("canvas", true)]
    public void Diagonal_border_keeps_the_full_cell_slope_inside_a_fragment(string mode, bool rounded) {
        var cell = new PdfTableCell(string.Empty).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        byte[] bytes = Render(mode, cell, OfficeTextVerticalAlignment.Top, style => {
            style.CornerRadius = global::OfficeIMO.OfficeLength.Points(rounded ? 4 : 0);
            style.CellBorders = new Dictionary<(int, int), PdfCellBorder> { [(0, 0)] = new PdfCellBorder {
                Top = false, Right = false, Bottom = false, Left = false, DiagonalDown = true, Width = global::OfficeIMO.OfficeLength.Points(1), Color = global::OfficeIMO.OfficeColor.Black
            } };
        });
        string content = PdfTestContentText.ReadDecoded(bytes);
        Assert.Contains("24 156 m 124 108 l S", content);
        Assert.Contains("24 132 100 24 re W n", content);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(1, pdf.NumberOfPages);
    }

    [Fact]
    public void Viewport_rejects_interactive_cell_fields_that_require_separate_placement() {
        var viewport = new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24));
        var checkBox = new PdfTableCell("Check", checkBoxes: new[] { new PdfTableCellCheckBox("check") });
        var field = new PdfTableCell("Field", formFields: new[] { PdfTableCellFormField.TextField("field") });
        Assert.Throws<ArgumentException>(() => checkBox.WithViewport(viewport));
        Assert.Throws<ArgumentException>(() => field.WithViewport(viewport));
        Assert.Null(checkBox.WithViewport(null).Viewport);
        Assert.Single(checkBox.WithViewport(null).CheckBoxes);
    }
    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Vertical_fragments_keep_bottom_alignment_in_the_unsplit_cell(string mode) {
        var top = new PdfTableCell("Bottom").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        var bottom = new PdfTableCell("Bottom").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), offsetY: global::OfficeIMO.OfficeLength.Points(24)));
        using PdfPigDocument first = PdfPigDocument.Open(Render(mode, top, OfficeTextVerticalAlignment.Bottom));
        using PdfPigDocument second = PdfPigDocument.Open(Render(mode, bottom, OfficeTextVerticalAlignment.Bottom));
        Assert.DoesNotContain("Bottom", first.GetPage(1).Text);
        Assert.Contains("Bottom", second.GetPage(1).Text);
        Assert.Equal(1, first.NumberOfPages);
        Assert.Equal(1, second.NumberOfPages);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Horizontal_fragments_keep_left_aligned_text_at_its_original_origin(string mode) {
        var left = new PdfTableCell("Left").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24)));
        var right = new PdfTableCell("Left").WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), offsetX: global::OfficeIMO.OfficeLength.Points(100)));
        using PdfPigDocument first = PdfPigDocument.Open(Render(mode, left, OfficeTextVerticalAlignment.Top));
        using PdfPigDocument second = PdfPigDocument.Open(Render(mode, right, OfficeTextVerticalAlignment.Top));
        Assert.Contains("Left", first.GetPage(1).Text);
        Assert.DoesNotContain("Left", second.GetPage(1).Text);
        Assert.InRange(first.GetPage(1).Letters[0].StartBaseLine.X, 23.9, 24.1);
    }

    [Fact]
    public void Viewport_survives_cell_copy_operations_and_rejects_unusable_geometry() {
        var viewport = new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(48), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24));
        var original = new PdfTableCell("Linked", linkUri: "https://example.com/", namedDestinationName: "Source").WithViewport(viewport);
        PdfTableCell copied = original.WithNoWrap().WithNamedDestination("Fragment");
        Assert.Same(viewport, copied.Viewport);
        Assert.Equal("https://example.com/", copied.LinkUri);
        Assert.Equal("Fragment", copied.NamedDestinationName);
        Assert.Equal("Linked", original.Text);
        Assert.Equal("Source", original.NamedDestinationName);
        Assert.Null(copied.WithViewport(null).Viewport);
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(1)));
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), offsetY: global::OfficeIMO.OfficeLength.Points(1)));


    }

    private static byte[] Render(string mode, PdfTableCell cell, OfficeTextVerticalAlignment alignment, Action<PdfTableStyle>? configure = null, PdfTableCell? adjacentCell = null) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        style.LineHeight = 1.2;
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(24) };
        style.VerticalAlignments = new List<OfficeTextVerticalAlignment> { alignment };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.CellSpacing = global::OfficeIMO.OfficeLength.Points(0);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        configure?.Invoke(style);
        var cells = new[] { adjacentCell == null ? new[] { cell } : new[] { cell, adjacentCell } };
        return mode switch {
            "flow" => PdfDocument.Create(options).Table(cells, style: style).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
            "column" => PdfDocument.Create(options).Compose(compose => compose.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })))))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
            "canvas" => PdfDocument.Create(options).Canvas(canvas => canvas.Table(cells, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(24), style)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
            _ => throw new ArgumentOutOfRangeException(nameof(mode))
        };
    }
}
