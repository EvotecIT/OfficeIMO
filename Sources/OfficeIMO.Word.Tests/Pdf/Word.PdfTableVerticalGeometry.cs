using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(true, 18D)]
    [InlineData(false, 80D)]
    public void SaveAsPdf_TableAutoRowIgnoresStoredHeight(bool automatic, double advance) {
        using var document = WordDocument.Create();
        var table = document.AddTable(2, 1);
        table.Edit(t => {
            t.TableProperties!.TableStyle = null;
            t.TableProperties.TableBorders = null;
        });
        var first = table.Rows[0];
        first.Edit(row => row.TableRowProperties = new TableRowProperties(new TableRowHeight {
            Val = 1600U, HeightType = automatic ? HeightRuleValues.Auto : null
        }));
        SetVerticalGeometryCellText(first.Cells[0].Paragraphs[0], "First");
        SetVerticalGeometryCellText(table.Rows[1].Cells[0].Paragraphs[0], "Second");

        using var pdf = OpenVerticalGeometryPdf(document);
        Assert.Equal(advance, VerticalGeometryBaseline(pdf, "First") - VerticalGeometryBaseline(pdf, "Second"), 2);
    }

    [Theory]
    [InlineData(false, 12D)]
    [InlineData(true, 0D)]
    public void SaveAsPdf_TableRowMarginsAffectVerticalLayoutAndAllowCellOverride(bool clearTop, double top) {
        using var document = WordDocument.Create();
        var table = document.AddTable(2, 2);
        table.Edit(t => {
            t.TableProperties!.TableStyle = null;
            t.TableProperties.TableBorders = null;
        });
        foreach (var row in table.Rows) row.Height = OfficeLength.Points(50D);
        table.Rows[0].Edit(row => row.PrependChild(new TablePropertyExceptions(new TableCellMarginDefault(
            new TopMargin { Width = "240", Type = TableWidthUnitValues.Dxa },
            new BottomMargin { Width = "120", Type = TableWidthUnitValues.Dxa }))));
        if (clearTop) table.Rows[0].Cells[0].MarginTop = OfficeLength.Zero;
        // The second cell's direct zero keeps its top margin out of the row maximum.
        table.Rows[0].Cells[1].MarginTop = OfficeLength.Zero;
        table.Rows[0].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        SetVerticalGeometryCellText(table.Rows[0].Cells[0].Paragraphs[0], "Upper");
        SetVerticalGeometryCellText(table.Rows[0].Cells[1].Paragraphs[0], "Lower");
        SetVerticalGeometryCellText(table.Rows[1].Cells[0].Paragraphs[0], "Nextrow");

        using var pdf = OpenVerticalGeometryPdf(document);
        double next = VerticalGeometryBaseline(pdf, "Nextrow");
        Assert.Equal(56D - top, VerticalGeometryBaseline(pdf, "Upper") - next, 2);
        Assert.Equal(24D, VerticalGeometryBaseline(pdf, "Lower") - next, 2);
    }

    [Theory]
    [InlineData(false, 0D)]
    [InlineData(true, 18D)]
    public void SaveAsPdf_TableContextualSpacingRespectsCompatibilitySetting(bool allowSpacingInTable, double gap) {
        using var document = WordDocument.Create();
        if (allowSpacingInTable) WordPartXml.EditSettings(document, settings =>
            settings.GetFirstChild<Compatibility>()!.AddChild(new AllowSpaceOfSameStyleInTable()));

        var cell = document.AddTable(1, 1).Rows[0].Cells[0];
        var first = cell.Paragraphs[0];
        var second = cell.AddParagraph("Second");
        SetVerticalGeometryCellText(first, "First");
        SetVerticalGeometryCellText(second, "Second");
        first.LineSpacingAfter = OfficeLength.Points(18D);
        second.LineSpacingBefore = OfficeLength.Points(12D);
        first.Edit(p => p.ParagraphProperties!.AddChild(new ContextualSpacing()));
        second.Edit(p => p.ParagraphProperties!.AddChild(new ContextualSpacing()));

        using var pdf = OpenVerticalGeometryPdf(document);
        Assert.Equal(18D + gap, VerticalGeometryBaseline(pdf, "First") - VerticalGeometryBaseline(pdf, "Second"), 2);
    }

    [Fact]
    public void SaveAsPdf_TableHiddenCellMarkDoesNotEnlargeItsRow() {
        using var document = WordDocument.Create();
        var table = document.AddTable(3, 1);
        table.Edit(t => {
            t.TableProperties!.TableStyle = null;
            t.TableProperties.TableBorders = null;
        });
        var empty = table.Rows[1].Cells[0];
        empty.HideMark = true;
        SetVerticalGeometryCellText(table.Rows[0].Cells[0].Paragraphs[0], "First");
        SetVerticalGeometryCellText(empty.Paragraphs[0], "");
        SetVerticalGeometryCellText(table.Rows[2].Cells[0].Paragraphs[0], "Last");

        using var pdf = OpenVerticalGeometryPdf(document);
        Assert.Equal(18D, VerticalGeometryBaseline(pdf, "First") - VerticalGeometryBaseline(pdf, "Last"), 2);
    }

    [Fact]
    public void SaveAsPdf_TablePositionDefaultsToMarginVerticalAnchor() {
        using var document = WordDocument.Create();
        SetVerticalGeometryCellText(document.AddParagraph(), "Before");
        var table = document.AddTable(1, 1);
        SetVerticalGeometryCellText(table.Rows[0].Cells[0].Paragraphs[0], "Floating");
        table.Edit(t => t.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin, TablePositionY = 1600
        });
        using var defaultAnchor = OpenVerticalGeometryPdf(document);
        table.Edit(t => t.TableProperties!.TablePositionProperties!.VerticalAnchor = VerticalAnchorValues.Margin);
        using var marginAnchor = OpenVerticalGeometryPdf(document);
        Assert.Equal(VerticalGeometryBaseline(marginAnchor, "Floating"), VerticalGeometryBaseline(defaultAnchor, "Floating"), 2);
    }

    private static void SetVerticalGeometryCellText(WordParagraph paragraph, string text) {
        paragraph.Text = text;
        paragraph.Edit(p => (p.ParagraphProperties ??= new ParagraphProperties()).SpacingBetweenLines =
            new SpacingBetweenLines { Before = "0", After = "0", Line = "360", LineRule = LineSpacingRuleValues.Exact });
    }

    private static PdfPigDocument OpenVerticalGeometryPdf(WordDocument document) =>
        PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(400), OfficeLength.Points(500)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(40)),
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes());

    private static double VerticalGeometryBaseline(PdfPigDocument pdf, string text) {
        Assert.Single(pdf.GetPages());
        return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;
    }
}
