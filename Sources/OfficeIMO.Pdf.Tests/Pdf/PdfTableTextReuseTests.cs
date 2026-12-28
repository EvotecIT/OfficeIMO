using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableTextReuseTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RepeatedTextRetainsEachCellsSpacingAndScaling(bool rowColumn, bool horizontalScaling) {
        byte[] Render(bool laidOutEachTime) {
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            };
            var style = PdfTableStyles.Minimal();
            style.HeaderRowCount = 0;
            style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            style.CellPaddingLeft = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
            style.CellPaddingRight = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
            style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100) };
            int made = 0;
            PdfTextRun Plain() => PdfTextRun.Create("AB", color: CellColor(laidOutEachTime, made++));
            PdfTextRun styled = horizontalScaling
                ? Plain().WithHorizontalTextScaling(150)
                : Plain().WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(10));
            var rows = new[] { new[] {
                PdfTableCell.RichTextCell(new[] { Plain() }),
                PdfTableCell.RichTextCell(new[] { styled }),
                PdfTableCell.RichTextCell(new[] { Plain() })
            } };
            PdfDocument document = PdfDocument.Create(options);
            if (rowColumn) document.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style })));
            else document.Table(rows, style: style);
            return document.ToBytes();
        }

        byte[] expected = Render(true);
        using (var control = UglyToad.PdfPig.PdfDocument.Open(expected)) {
            var letters = control.GetPage(1).Letters;
            Assert.Equal("ABABAB", string.Concat(letters.Select(letter => letter.Value)));
            double plainAdvance = letters[1].StartBaseLine.X - letters[0].StartBaseLine.X;
            double styledAdvance = letters[3].StartBaseLine.X - letters[2].StartBaseLine.X;
            Assert.True(styledAdvance > plainAdvance + 1D,
                "The control must exercise different glyph placement for the styled cell.");
        }
        AssertSameLetters(expected, Render(false));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedImportedNoWrapCellsRetainThePageFrameWrappingPolicy(bool rowColumn) {
        byte[] Render(bool laidOutEachTime) {
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(400)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            };
            var style = PdfTableStyles.Minimal();
            style.HeaderRowCount = 0;
            style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            style.CellPaddingLeft = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
            style.CellPaddingRight = style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
            style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(270) };
            // Imported Word tables retain this policy after their grid widths
            // are resolved. Oversized no-wrap text must fit that page frame.
            style.AutoFitWidthUsesContentMinimum = true;
            var rows = Enumerable.Range(0, 3).Select(index => new[] {
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Alpha beta gamma delta epsilon",
                    color: CellColor(laidOutEachTime, index)) }).WithNoWrap(),
                new PdfTableCell("R" + index.ToString("D3"))
            }).ToArray();
            PdfDocument document = PdfDocument.Create(options);
            if (rowColumn) document.Compose(root => root.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
            else document.Table(rows, style: style);
            return document.ToBytes();
        }
        byte[] actual = Render(false);
        AssertSameLetters(Render(true), actual);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(actual);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        Assert.Equal(3, words.Count(word => word.Text == "epsilon"));
        Assert.All(words.Where(word => !word.Text.StartsWith("R", StringComparison.Ordinal)),
            word => Assert.InRange(word.BoundingBox.Right, 20D, 110.01D));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedCellsRetainTextAndGeometryAcrossUnequalColumnContinuations(bool embedded) {
        byte[] Render(bool laidOutEachTime) {
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(420)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            };
            if (embedded) {
                options.EmbedStandardFont(PdfStandardFont.Helvetica,
                    File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!), "ColumnTableFont");
            }
            var style = PdfTableStyles.Minimal();
            style.HeaderRowCount = 0;
            style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
            style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
            style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
            style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
            style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
            style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0);
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
            style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(35), null };
            var rows = Enumerable.Range(0, 18).Select(index => new[] {
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("R" + index.ToString("D3"), color: CellColor(laidOutEachTime, index)) }),
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau",
                    color: CellColor(laidOutEachTime, index)) })
            }).ToArray();
            return PdfDocument.Create(options).Columns(content => content.Table(rows, new PdfTableOptions { Style = style }),
                new PdfMultiColumnOptions {
                    BalanceLastPage = false,
                    ColumnDefinitions = new[] {
                        new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(100)), global::OfficeIMO.OfficeLength.Points(20)),
                        new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(260)))
                    }
                }).ToBytes();
        }

        byte[] actual = Render(false);
        AssertSameLetters(Render(true), actual);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(actual);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        for (int index = 0; index < 18; index++)
            Assert.Single(words, word => word.Text == "R" + index.ToString("D3"));
        Assert.Equal(18, words.Count(word => word.Text == "Alpha"));
        Assert.Equal(18, words.Count(word => word.Text == "tau"));
        Assert.Contains(words, word => word.BoundingBox.Left < 30);
        Assert.Contains(words, word => word.BoundingBox.Left > 130);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RepeatedCellsRetainWrappingFontsAndPositions(bool rowColumn, bool embedded) {
        byte[]? fontData = embedded ? File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!) : null;
        byte[] actual = CreateTable(rowColumn, fontData, laidOutEachTime: false);
        byte[] expected = CreateTable(rowColumn, fontData, laidOutEachTime: true);
        AssertSameLetters(expected, actual);
    }

    [Fact]
    public void RepeatedCellsRetainStatefulLineBreakCallbacks() {
        int actualCalls = 0, expectedCalls = 0;
        byte[] actual = CreateTable(false, null, laidOutEachTime: false, token => {
            actualCalls++;
            return new[] { actualCalls % 2 == 0 ? 5 : 4 };
        });
        byte[] expected = CreateTable(false, null, laidOutEachTime: true, token => {
            expectedCalls++;
            return new[] { expectedCalls % 2 == 0 ? 5 : 4 };
        });
        Assert.True(actualCalls > 1);
        Assert.Equal(expectedCalls, actualCalls);
        AssertSameLetters(expected, actual);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedViewportCellsRetainFullContentWidthsAndFragmentClipping(bool rowColumn) {
        AssertSameLetters(CreateViewportTable(rowColumn, laidOutEachTime: true),
            CreateViewportTable(rowColumn, laidOutEachTime: false));
    }

    private static byte[] CreateViewportTable(bool rowColumn, bool laidOutEachTime) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(800)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var style = PdfTableStyles.Minimal();
        style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(120) };
        var rows = new List<PdfTableCell[]>();
        for (int rowIndex = 0; rowIndex < 3; rowIndex++) {
            var cells = new PdfTableCell[3];
            for (int columnIndex = 0; columnIndex < cells.Length; columnIndex++) {
                double contentWidth = 70 * (columnIndex + 1);
                double offset = rowIndex < 2 ? 0 : Math.Min(70, contentWidth - 70);
                cells[columnIndex] = PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Create("Alpha beta gamma delta epsilon zeta", color: CellColor(laidOutEachTime, rowIndex * 3 + columnIndex))
                }).WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(contentWidth), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(120), offsetX: global::OfficeIMO.OfficeLength.Points(offset)));
            }
            rows.Add(cells);
        }
        PdfDocument document = PdfDocument.Create(options);
        if (rowColumn) {
            document.Compose(root => root.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }
        return document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    private static byte[] CreateTable(bool rowColumn, byte[]? fontData, bool laidOutEachTime, Func<string, IReadOnlyList<int>>? lineBreaks = null) {
        int count = rowColumn ? 12 : 96;
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(800)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        if (fontData != null) options.EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "TableFont");
        if (lineBreaks != null) options.TextLineBreakCallback = lineBreaks;
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 1;
        style.FooterRowCount = 1;
        style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(12);
        style.FooterFontSize = global::OfficeIMO.OfficeLength.Points(8);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(190), global::OfficeIMO.OfficeLength.Points(80) };
        int made = 0;
        var rows = new List<PdfTableCell[]>();
        for (int index = 0; index < count; index++) {
            string text = lineBreaks == null ? "Alpha beta gamma delta" : "alphaomegabetagamma";
            PdfTableCell Cell(string value, bool noWrap = false) =>
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create(value, color: CellColor(laidOutEachTime, made++)) }).WithNoWrap(noWrap);
            rows.Add(new[] { Cell(text, index % 3 == 0), Cell(text), Cell("R" + index.ToString("D3")) });
        }
        PdfDocument document = PdfDocument.Create(options);
        if (rowColumn) {
            document.Compose(root => root.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }
        return document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    [Fact]
    public void RepeatedTextKeepsEachCellsOwnFormatting() {
        var red = new OfficeColor(200, 0, 0);
        PdfTextRun[] looks = {
            PdfTextRun.Create("Open"), PdfTextRun.Create("Open", color: red), new PdfTextRun("Open", bold: true),
            PdfTextRun.Create("Open", fontSize: OfficeLength.Points(14)), PdfTextRun.Create("Open", standardFont: PdfStandardFont.Courier)
        };
        // Every look occurs often enough for its layout to be shared, and always beside the same text in another look.
        PdfTableCell[][] rows = Enumerable.Range(0, 4).Select(_ => looks.Select(run => PdfTableCell.RichTextCell(new[] { run })).ToArray()).ToArray();
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(PdfDocument.Create(new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica }).Table(rows, style: style).ToBytes());

        var starts = pdf.GetPage(1).Letters.Where(letter => letter.Value == "O").ToArray();
        Assert.Equal(20, starts.Length);
        string Look(int index) => starts[index].FontName + "|" + starts[index].PointSize + "|" + starts[index].Color;
        Assert.Equal(5, Enumerable.Range(0, 5).Select(Look).Distinct().Count());
        for (int index = 5; index < starts.Length; index++) Assert.Equal(Look(index % 5), Look(index));
    }

    // A colour of its own keeps a cell from sharing the layout of the same text elsewhere, without moving a letter.
    private static OfficeColor? CellColor(bool unique, int index) => unique ? new OfficeColor(0, (byte)(index / 256), (byte)(index % 256)) : null;

    private static void AssertSameLetters(byte[] expected, byte[] actual) {
        using var expectedPdf = UglyToad.PdfPig.PdfDocument.Open(expected);
        using var actualPdf = UglyToad.PdfPig.PdfDocument.Open(actual);
        Assert.Equal(expectedPdf.NumberOfPages, actualPdf.NumberOfPages);
        for (int page = 1; page <= expectedPdf.NumberOfPages; page++) {
            var expectedLetters = expectedPdf.GetPage(page).Letters;
            var actualLetters = actualPdf.GetPage(page).Letters;
            Assert.NotEmpty(actualLetters);
            Assert.Equal(expectedLetters.Select(letter => (letter.Value, letter.FontName, letter.PointSize, letter.BoundingBox)),
                actualLetters.Select(letter => (letter.Value, letter.FontName, letter.PointSize, letter.BoundingBox)));
        }
    }
}
