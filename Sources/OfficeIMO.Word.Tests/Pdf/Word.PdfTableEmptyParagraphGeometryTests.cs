using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(12, false, 1)]
    [InlineData(24, false, 1)]
    [InlineData(12, true, 1)]
    [InlineData(12, false, 2)]
    public void SaveAsPdf_EmptyTableParagraphRetainsItsMarkLineHeight(int fontSize, bool spaces, int paragraphs) {
        // Compare persisted PDF geometry with a visible character using the
        // same paragraph-mark font. Empty and spacing-only marks occupy a line
        // without adding synthetic visible characters to the result.
        double control = GetEmptyTableParagraphAdvance(fontSize, spaces ? "   X" : "X", paragraphs);
        double empty = GetEmptyTableParagraphAdvance(fontSize, spaces ? "   " : string.Empty, paragraphs);
        Assert.Equal(control, empty, 2);
        Assert.True(empty > fontSize * paragraphs);
    }

    [Fact]
    public void SaveAsPdf_EmptyTableParagraphKeepsExplicitVerticalMargins() {
        double zero = GetEmptyTableParagraphAdvance(12, string.Empty, 1);
        double inset = GetEmptyTableParagraphAdvance(12, string.Empty, 1, top: 120, bottom: 180);
        Assert.Equal(15D, inset - zero, 2);
    }

    [Fact]
    public void SaveAsPdf_PartialCellMarginsRetainWordHorizontalDefaultsAndExplicitZero() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
        table.ConditionalFormattingFirstRow = false;
        table.Edit(t => t.TableProperties!.TableCellMarginDefault = new W.TableCellMarginDefault(
            new W.TopMargin { Width = "0", Type = W.TableWidthUnitValues.Dxa },
            new W.BottomMargin { Width = "0", Type = W.TableWidthUnitValues.Dxa }));
        for (int row = 0; row < 2; row++) {
            WordParagraph paragraph = table.Rows[row].Cells[0].Paragraphs[0];
            paragraph.Text = row == 0 ? "DefaultInset" : "ExplicitZero";
            paragraph.FontFamily = "Arial";
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        table.Rows[1].Cells[0].MarginLeft = global::OfficeIMO.OfficeLength.Zero;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        double defaultX = Assert.Single(words, word => word.Text == "DefaultInset").Letters[0].StartBaseLine.X;
        double explicitX = Assert.Single(words, word => word.Text == "ExplicitZero").Letters[0].StartBaseLine.X;
        // The explicit zero inset still clears half of the collapsed 0.5pt grid border.
        Assert.Equal(5.4D - 0.25D, defaultX - explicitX, 2);
    }

    private static double GetEmptyTableParagraphAdvance(int fontSize, string text, int paragraphs, short top = 0, short bottom = 0) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
        table.ConditionalFormattingFirstRow = false;
        foreach (WordTableRow row in table.Rows) {
            WordTableCell cell = row.Cells[0];
            cell.MarginTop = global::OfficeIMO.OfficeLength.Zero;
            cell.MarginBottom = global::OfficeIMO.OfficeLength.Zero;
            WordParagraph paragraph = cell.Paragraphs[0];
            paragraph.FontFamily = "Arial";
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1);
        }
        table.Rows[0].Cells[0].Paragraphs[0].Text = "TopMarker";
        table.Rows[2].Cells[0].Paragraphs[0].Text = "BottomMarker";
        WordTableCell middle = table.Rows[1].Cells[0];
        middle.MarginTop = global::OfficeIMO.OfficeLength.Points((top) / 20D);
        middle.MarginBottom = global::OfficeIMO.OfficeLength.Points((bottom) / 20D);
        for (int index = 0; index < paragraphs; index++) {
            WordParagraph paragraph = index == 0 ? middle.Paragraphs[0] : middle.AddParagraph();
            paragraph.FontFamily = "Arial";
            paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1);
            paragraph.Edit(p => {
                p.RemoveAllChildren<W.Run>();
                p.ParagraphProperties!.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(
                    new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
                    new W.FontSize { Val = (fontSize * 2).ToString(System.Globalization.CultureInfo.InvariantCulture) });
                if (text.Length > 0)
                    p.Append(new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
                        new W.FontSize { Val = (fontSize * 2).ToString(System.Globalization.CultureInfo.InvariantCulture) }),
                        new W.Text(text) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
            });
        }
        string xml = WordPartXml.Document(document).OuterXml;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(xml, WordPartXml.Document(document).OuterXml);
        var words = pdf.GetPage(1).GetWords().ToArray();
        if (string.IsNullOrWhiteSpace(text)) Assert.DoesNotContain(words, word => word.Text == "X");
        return Assert.Single(words, word => word.Text == "TopMarker").Letters[0].StartBaseLine.Y -
            Assert.Single(words, word => word.Text == "BottomMarker").Letters[0].StartBaseLine.Y;
    }
}
