using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(WordTableLayoutMode.AutoFit, true, 72, 90D)]
    [InlineData(WordTableLayoutMode.AutoFit, false, 72, 176.4D)]
    [InlineData(WordTableLayoutMode.Fixed, true, 72, 72D)]
    [InlineData(WordTableLayoutMode.Fixed, false, 72, 72D)]
    [InlineData(WordTableLayoutMode.AutoFit, true, 216, 216D)]
    [InlineData(WordTableLayoutMode.AutoFit, false, 216, 216D)]
    [InlineData(WordTableLayoutMode.Fixed, true, 216, 216D)]
    [InlineData(WordTableLayoutMode.Fixed, false, 216, 216D)]
    public void SaveAsPdf_MixedPercentageRowsRetainTheOrderedContentAndAbsolutePreferences(
        WordTableLayoutMode layout, bool percentageFirst, int absolutePoints, double expectedWidth) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateAutomaticWidthControl(document, 3000, 3000);
        table.AddRow();
        table.LayoutMode = layout;
        table.Edit(t => t.TableProperties!.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Auto, Width = "0" });
        for (int row = 0; row < 2; row++) {
            for (int column = 0; column < 2; column++) {
                WordTableCell cell = table.Rows[row].Cells[column];
                cell.Paragraphs[0].Text = column == 0 ? "SA SA SA SA SA SA SA SA" : "SB SB SB SB";
                ConfigurePartialColumnParagraph(cell.Paragraphs[0]);
                cell.PaddingLeft = global::OfficeIMO.OfficeLength.Points(5.4D); cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(5.4D);
                cell.PaddingTop = global::OfficeIMO.OfficeLength.Zero; cell.PaddingBottom = global::OfficeIMO.OfficeLength.Zero;
                bool percentage = (row == column) == percentageFirst;
                cell.Edit(markup => markup.TableCellProperties!.TableCellWidth = new W.TableCellWidth {
                    Type = percentage ? W.TableWidthUnitValues.Pct : W.TableWidthUnitValues.Dxa,
                    Width = percentage ? "2500" : (absolutePoints * 20).ToString()
                });
            }
        }
        var fonts = new OfficeIMO.Pdf.PdfCreateOptions();
        fonts.RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily("Arial",
            OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 600,
                Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = fonts
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = Assert.Single(pdf.GetPages());
        var letters = page.Letters.ToArray();
        string rowText = string.Concat(Enumerable.Repeat("SA", 8)) + string.Concat(Enumerable.Repeat("SB", 4));
        Assert.Equal(rowText + rowText, string.Concat(letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.Value)));
        double first = letters[0].StartBaseLine.X;
        double second = letters[Array.FindIndex(letters, letter => letter.Value == "B") - 1].StartBaseLine.X;
        Assert.InRange(second - first, expectedWidth - .05D, expectedWidth + .05D);
    }

    [Theory]
    [InlineData(2500, 1440, WordTableWidthKind.Length, 41.9D)]
    [InlineData(3750, 1440, WordTableWidthKind.Length, 62.85D)]
    [InlineData(2500, 0, WordTableWidthKind.Auto, 80.9D)]
    [InlineData(3750, 0, WordTableWidthKind.Auto, 121.35D)]
    [InlineData(2500, 0, WordTableWidthKind.Length, 11.8D)]
    public void SaveAsPdf_FixedAutomaticPercentageFramesRetainUsableCellWidthsInNarrowContainers(
        int percentage, int otherWidth, WordTableWidthKind otherType, double expectedFirstWidth) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateAutomaticWidthControl(document, 3000, 3000);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Edit(t => t.TableProperties!.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Auto, Width = "0" });
        for (int column = 0; column < 2; column++) {
            WordTableCell cell = table.Rows[0].Cells[column];
            cell.Paragraphs[0].Text = column == 0 ? "A" : "B";
            cell.Width = TableWidthFixture(column == 0 ? WordTableWidthKind.Percent : otherType, column == 0 ? percentage : otherWidth);
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(164D),OfficeIMO.OfficeLength.Points(792D)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72D))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = Assert.Single(pdf.GetPages()).Letters;
        Assert.Equal("AB", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Equal(expectedFirstWidth, letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, 2);
    }

    [Theory]
    [InlineData(false, 1250, 63.333D, 84D)]
    [InlineData(true, 1250, 75D, 100.364D)]
    [InlineData(true, 3750, 201D, 41.767D)]
    public void SaveAsPdf_FixedMixedPercentageColumnsRemoveSpacingFromCachedGridPreferences(
        bool explicitFrame, int percentage, double expectedFirstAdvance, double expectedSecondAdvance) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateBorderFrameControl(document, 1, 3, 120);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Edit(t => t.TableProperties!.TableWidth = new W.TableWidth {
            Type = explicitFrame ? W.TableWidthUnitValues.Dxa : W.TableWidthUnitValues.Auto,
            Width = explicitFrame ? "6000" : "0"
        });
        table.GridColumnWidths = new List<int> { 2000, 2000, 2000 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        for (int column = 0; column < 3; column++) {
            WordTableCell cell = table.Rows[0].Cells[column];
            cell.Paragraphs[0].Text = ((char)('A' + column)).ToString();
            cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(2.7D);
            cell.Width = TableWidthFixture(column == 0 ? WordTableWidthKind.Percent : column == 1 ? WordTableWidthKind.Length : WordTableWidthKind.Auto, column == 0 ? percentage : column == 1 ? 1440 : 0);
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = Assert.Single(pdf.GetPages()).Letters;
        Assert.Equal("ABC", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(letters[1].StartBaseLine.X - letters[0].StartBaseLine.X, expectedFirstAdvance - .05D, expectedFirstAdvance + .05D);
        Assert.InRange(letters[2].StartBaseLine.X - letters[1].StartBaseLine.X, expectedSecondAdvance - .05D, expectedSecondAdvance + .05D);
    }

    [Fact]
    public void SaveAsPdf_ZeroSpacingPercentageAutoFitReservesFullBorderPaintInIntrinsicWidths() {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateBorderFrameControl(document, 1, 2, 0);
        table.Edit(t => {
            t.TableProperties!.TableCellSpacing = new W.TableCellSpacing { Type = W.TableWidthUnitValues.Dxa, Width = "0" };
            t.TableProperties.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Auto, Width = "0" };
        });
        for (int column = 0; column < 2; column++) {
            WordTableCell cell = table.Rows[0].Cells[column];
            cell.Paragraphs[0].Text = column == 0 ? "SA" : "SB";
            cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(2.7D);
            cell.Width = WordTableWidth.Percent((2500) / 50d);
        }
        var fonts = new OfficeIMO.Pdf.PdfCreateOptions();
        fonts.RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily("Arial",
            OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 600,
                Enumerable.Range(32, 95).ToArray())));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = fonts
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = Assert.Single(pdf.GetPages()).Letters;
        Assert.Equal("SASB", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(letters[2].StartBaseLine.X - letters[0].StartBaseLine.X, 20.8D, 20.805D);
        Assert.Single(letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)).Distinct());
    }

    [Theory]
    [InlineData(WordTableWidthKind.Auto, 3750, 125.35D)]
    [InlineData(WordTableWidthKind.Nil, 3750, 125.35D)]
    [InlineData(WordTableWidthKind.Auto, 5000, 100D)]
    [InlineData(WordTableWidthKind.Nil, 5000, 100D)]
    public void SaveAsPdf_SingleColumnPercentageFrameRemovesBothOuterSpacingSharesFromCachedWidths(
        WordTableWidthKind cachedType, int percentage, double expectedFrameWidth) {
        using WordDocument document = WordDocument.Create();
        WordTable table = CreateBorderFrameControl(document, 2, 1, 120);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Edit(t => t.TableProperties!.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Auto, Width = "0" });
        table.GridColumnWidths = new List<int> { 2000 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        for (int row = 0; row < 2; row++) {
            WordTableCell cell = table.Rows[row].Cells[0];
            cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(2.7D);
            cell.Width = TableWidthFixture(row == 0 ? WordTableWidthKind.Percent : cachedType, row == 0 ? percentage : 0);
            cell.Paragraphs[0].Text = "Alpha Bravo Charlie";
        }
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = Assert.Single(pdf.GetPages());
        Assert.Equal("AlphaBravoCharlieAlphaBravoCharlie", string.Concat(page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).Select(letter => letter.Value)));
        var boxes = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle())
            .Where(box => box.HasValue).Select(box => box!.Value).ToArray();
        Assert.InRange(boxes.Max(box => box.Right) - boxes.Min(box => box.Left),
            expectedFrameWidth - .05D, expectedFrameWidth + .05D);
    }
}
