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
        byte[] Render(bool explicitSize) {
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
            PdfTextRun Plain() => PdfTextRun.Create("AB", fontSize: explicitSize ? OfficeLength.Points(10) : (OfficeLength?)null);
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
        byte[] Render(bool explicitSize) {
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
                    fontSize: ((double?)(explicitSize ? 10 : null) is double physicalLength3 ? global::OfficeIMO.OfficeLength.Points(physicalLength3) : (global::OfficeIMO.OfficeLength?)null)) }).WithNoWrap(),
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
        byte[] Render(bool explicitSize) {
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
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("R" + index.ToString("D3"), fontSize: ((double?)(explicitSize ? 10 : null) is double physicalLength4 ? global::OfficeIMO.OfficeLength.Points(physicalLength4) : (global::OfficeIMO.OfficeLength?)null)) }),
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create("Alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau",
                    fontSize: ((double?)(explicitSize ? 10 : null) is double physicalLength5 ? global::OfficeIMO.OfficeLength.Points(physicalLength5) : (global::OfficeIMO.OfficeLength?)null)) })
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
        byte[] implicitSize = CreateTable(rowColumn, fontData, explicitSize: false);
        byte[] explicitSize = CreateTable(rowColumn, fontData, explicitSize: true);
        AssertSameLetters(explicitSize, implicitSize);
    }

    [Fact]
    public void RepeatedCellsRetainStatefulLineBreakCallbacks() {
        int implicitCalls = 0, explicitCalls = 0;
        byte[] implicitSize = CreateTable(false, null, explicitSize: false, token => {
            implicitCalls++;
            return new[] { implicitCalls % 2 == 0 ? 5 : 4 };
        });
        byte[] explicitSize = CreateTable(false, null, explicitSize: true, token => {
            explicitCalls++;
            return new[] { explicitCalls % 2 == 0 ? 5 : 4 };
        });
        Assert.True(implicitCalls > 1);
        Assert.Equal(explicitCalls, implicitCalls);
        AssertSameLetters(explicitSize, implicitSize);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedViewportCellsRetainFullContentWidthsAndFragmentClipping(bool rowColumn) {
        AssertSameLetters(CreateViewportTable(rowColumn, explicitSize: true),
            CreateViewportTable(rowColumn, explicitSize: false));
    }

    private static byte[] CreateViewportTable(bool rowColumn, bool explicitSize) {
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
                    PdfTextRun.Create("Alpha beta gamma delta epsilon zeta", fontSize: ((double?)(explicitSize ? 10 : null) is double physicalLength6 ? global::OfficeIMO.OfficeLength.Points(physicalLength6) : (global::OfficeIMO.OfficeLength?)null))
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

    private static byte[] CreateTable(bool rowColumn, byte[]? fontData, bool explicitSize, Func<string, IReadOnlyList<int>>? lineBreaks = null) {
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
        var rows = new List<PdfTableCell[]>();
        for (int index = 0; index < count; index++) {
            double size = index == 0 ? 12 : index == count - 1 ? 8 : 10;
            string text = lineBreaks == null ? "Alpha beta gamma delta" : "alphaomegabetagamma";
            PdfTableCell Cell(string value, bool noWrap = false) =>
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create(value, fontSize: ((double?)(explicitSize ? size : null) is double physicalLength7 ? global::OfficeIMO.OfficeLength.Points(physicalLength7) : (global::OfficeIMO.OfficeLength?)null)) }).WithNoWrap(noWrap);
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
