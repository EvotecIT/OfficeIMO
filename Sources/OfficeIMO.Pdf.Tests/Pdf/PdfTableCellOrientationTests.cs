using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableCellOrientationTests {
    [Theory]
    [InlineData(false, -90)]
    [InlineData(true, -90)]
    [InlineData(false, 90)]
    [InlineData(true, 90)]
    public void Exact_spacing_retains_overlapping_ink_at_the_physical_cell_edge(bool inColumn, int rotation) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        var paragraphs = new[] { "ABCD", "EFGH", "IJKL", "MNOP", "QRST" }
            .Select(text => new PdfTableCellParagraph(new[] { PdfTextRun.Create(text) },
                fontSize: global::OfficeIMO.OfficeLength.Points(12), lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(6)))).ToArray();
        var cell = new PdfTableCell(paragraphs.SelectMany(paragraph => paragraph.Runs), paragraphs,
            textRotation: rotation, linkUri: "https://example.com/turned-clip");
        var cells = new[] { new[] { cell } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })));
        else document.Table(cells, style: style);
        byte[] bytes = document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        Assert.Contains(page.Letters, letter => letter.Value == "I");
        Assert.DoesNotContain(page.Letters, letter => letter.Value == "Q");
        var bounds = Assert.Single(PdfInspector.Inspect(bytes).GetAnnotationsBySubtype("Link"));
        var overlapping = page.Letters.First(letter => letter.Value == "I");
        var inkX = new[] { overlapping.BoundingBox.BottomLeft.X, overlapping.BoundingBox.BottomRight.X,
            overlapping.BoundingBox.TopLeft.X, overlapping.BoundingBox.TopRight.X };
        Assert.True(inkX.Max() > bounds.X1 && inkX.Min() < bounds.X2);
    }

    [Theory]
    [InlineData(false, -90)]
    [InlineData(true, -90)]
    [InlineData(false, 90)]
    [InlineData(true, 90)]
    public void Automatic_turned_columns_reserve_each_authored_paragraph_line_box(bool inColumn, int rotation) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0; style.AutoFitColumns = true;
        style.AutoFitWidthUsesContentMinimum = true; style.AutoFitUnspecifiedWidthToContent = true;
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        var first = new[] { new PdfTextRun("ABCD", fontSize: global::OfficeIMO.OfficeLength.Points(12)) };
        var second = new[] { new PdfTextRun("EFGH", fontSize: global::OfficeIMO.OfficeLength.Points(36)) };
        var paragraphs = new[] { new PdfTableCellParagraph(first, fontSize: global::OfficeIMO.OfficeLength.Points(12)),
            new PdfTableCellParagraph(second, fontSize: global::OfficeIMO.OfficeLength.Points(36)) };
        var cell = new PdfTableCell(first.Concat(second), paragraphs,
            textRotation: rotation, linkUri: "https://example.com/turned-paragraphs");
        var cells = new[] { new[] { cell } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })));
        else document.Table(cells, style: style);
        byte[] bytes = document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        Assert.Equal("ABCDEFGH", string.Concat(page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).Select(letter => letter.Value)));
        var bounds = Assert.Single(PdfInspector.Inspect(bytes).GetAnnotationsBySubtype("Link"));
        Assert.InRange(bounds.X2 - bounds.X1, 25, 100);
    }

    [Theory]
    [InlineData(false, -90)]
    [InlineData(true, -90)]
    [InlineData(false, 90)]
    [InlineData(true, 90)]
    public void Automatic_columns_measure_turned_text_on_the_cross_axis(bool inColumn, int rotation) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0; style.AutoFitColumns = true;
        style.AutoFitWidthUsesContentMinimum = true;
        style.AutoFitUnspecifiedWidthToContent = true;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        var cell = new PdfTableCell(new[] { PdfTextRun.Create("ABCDEFGHIJKLMNOPQRSTUVWXYZ") },
            paragraphs: null, textRotation: rotation, linkUri: "https://example.com/turned-width");
        var cells = new[] { new[] { cell } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })));
        else document.Table(cells, style: style);
        byte[] bytes = document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var link = Assert.Single(PdfInspector.Inspect(bytes).GetAnnotationsBySubtype("Link"));
        Assert.InRange(link.X2 - link.X1, 9, 20);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        Assert.Contains(page.Letters, letter => letter.Value == "A");
        var firstLetter = page.Letters.First(letter => letter.Value == "A");
        Assert.InRange(firstLetter.StartBaseLine.X, link.X1, link.X2);
    }

    [Theory]
    [InlineData(false, -90)]
    [InlineData(true, -90)]
    [InlineData(false, 90)]
    [InlineData(true, 90)]
    public void Turned_content_is_consumed_once_when_a_horizontal_neighbor_continues(bool inColumn, int rotation) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), null };
        var turned = new PdfTableCell(new[] { PdfTextRun.Create("TURNED") }, paragraphs: null,
            linkUri: "https://example.com/turned", textRotation: rotation,
            images: new[] { new PdfTableCellImage(PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(12), global::OfficeIMO.OfficeLength.Points(12)) });
        var cells = new[] { new[] { turned, new PdfTableCell(string.Join("\n",
            Enumerable.Range(1, 45).Select(line => "Line" + line.ToString("D2")))) } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })));
        else document.Table(cells, style: style);
        byte[] bytes = document.ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.NumberOfPages >= 3);
        string[] pageText = pdf.GetPages().Select(page => string.Concat(page.Letters.Select(letter => letter.Value))).ToArray();
        Assert.Contains("TURNED", pageText[0]);
        Assert.All(pageText.Skip(1), text => Assert.DoesNotContain("TURNED", text));
        Assert.Equal(1, pdf.GetPages().Sum(page => page.NumberOfImages));
        Assert.Single(PdfInspector.Inspect(bytes).GetAnnotationsBySubtype("Link"));
        string allText = string.Concat(pageText);
        for (int line = 1; line <= 45; line++) Assert.Contains("Line" + line.ToString("D2"), allText);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    public void Turned_authored_run_sizes_follow_the_same_shrink_policy_as_canvas(string surface) {
        double canvasSize = GetShrunkTurnedFontSize("canvas");
        Assert.True(canvasSize < 48);
        Assert.Equal(canvasSize, GetShrunkTurnedFontSize(surface), 3);
    }

    private static double GetShrunkTurnedFontSize(string surface) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        } };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0; style.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        style.ShrinkTextToFit = true;
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(80) };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        var cells = new[] { new[] { new PdfTableCell(new[] { new PdfTextRun("ABCD", fontSize: global::OfficeIMO.OfficeLength.Points(48)) },
            paragraphs: null, textRotation: -90) } };
        PdfDocument document = PdfDocument.Create(options);
        byte[] bytes = surface switch {
            "flow" => document.Table(cells, style: style).ToBytes(),
            "column" => document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style }))).ToBytes(),
            "canvas" => document.Canvas(canvas => canvas.Table(cells, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80), style)).ToBytes(),
            _ => throw new ArgumentOutOfRangeException(nameof(surface))
        };
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        return pdf.GetPage(1).Letters.First(letter => letter.Value == "A").FontSize;
    }

    [Theory]
    [InlineData("flow", -90)]
    [InlineData("column", -90)]
    [InlineData("canvas", -90)]
    [InlineData("flow", 90)]
    [InlineData("column", 90)]
    [InlineData("canvas", 90)]
    public void Turned_cell_text_survives_cell_copies_and_each_rendering_surface(string surface, int rotation) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(80) };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        var cell = new PdfTableCell(new[] { PdfTextRun.Create("ABCD") }, paragraphs: null, textRotation: rotation)
            .WithNoWrap().WithNamedDestination("turned-cell")
            .WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80)));
        var cells = new[] { new[] { cell } };
        PdfDocument document = PdfDocument.Create(options);
        byte[] bytes = surface switch {
            "flow" => document.Table(cells, style: style).ToBytes(),
            "column" => document.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style }))).ToBytes(),
            "canvas" => document.Canvas(canvas => canvas.Table(cells, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80), style)).ToBytes(),
            _ => throw new ArgumentOutOfRangeException(nameof(surface))
        };
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = Assert.Single(pdf.GetPages());
        Assert.Equal("ABCD", string.Concat(page.Letters.Select(letter => letter.Value)));
        Assert.All(page.Letters, letter => {
            Assert.Equal(0, letter.EndBaseLine.X - letter.StartBaseLine.X, 3);
            Assert.True((letter.EndBaseLine.Y - letter.StartBaseLine.Y) * rotation > 0);
            Assert.InRange(letter.StartBaseLine.X, 24, 124);
            Assert.InRange(letter.StartBaseLine.Y, 76, 156);
        });
    }
}
