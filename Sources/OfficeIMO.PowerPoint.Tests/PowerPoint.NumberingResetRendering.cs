using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public sealed class PowerPointNumberingResetRenderingTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Saved_PPTX_parent_items_reset_deeper_rendered_counters(bool tableCell) {
        using var saved = new MemoryStream();
        using (var presentation = PowerPointDocument.Create()) {
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(500));
            AddNestedItems(presentation.AddSlide(), tableCell);
            presentation.Save(saved);
        }
        saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        Assert.Empty(reopened.ValidateWithSchema());
        var snapshot = reopened.Slides[0].CreateVisualSnapshot();
        string[] lines = snapshot.TextSpans.GroupBy(span => Math.Round(span.Y, 2))
            .OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.OrderBy(span => span.X).Select(span => span.Text)))
            .ToArray();
        Assert.Equal(ExpectedItems(), lines);
    }

    [Fact]
    public void Saved_PPTX_table_number_markers_reach_PDF_text() {
        using var saved = new MemoryStream();
        using (var presentation = PowerPointDocument.Create()) {
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(500));
            AddNestedItems(presentation.AddSlide(), tableCell: true);
            presentation.Save(saved);
        }
        saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        var result = reopened.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfReadDocument.Open(result.ToBytes());
        string text = pdf.ExtractText();
        AssertNumberedItemsInOrder(text);
        Assert.Equal(OfficeConversionLossKind.Approximation,
            Assert.Single(result.Report.Warnings, warning => warning.Code == "table-list-layout-approximation").LossKind);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PDF_table_markers_retain_separate_font_and_point_size(bool characterBullet) {
        using var presentation = PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(200));
        var cell = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) }).GetCell(0, 0);
        cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        cell.FontFamily = "Arial";
        var paragraph = cell.Paragraphs[0];
        paragraph.Text = "Separate marker";
        paragraph.Runs[0].FontFamily = "Arial";
        paragraph.Runs[0].FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (characterBullet) paragraph.Bullet('*');
        else paragraph.Numbered(PowerPointNumberingScheme.ArabicPeriod, 7);
        paragraph.BulletFontFamily("Times New Roman").BulletSize(global::OfficeIMO.OfficeLength.Points(11));
        using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        var result = reopened.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        var spans = PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0].GetTextSpans();
        var marker = Assert.Single(spans, span => span.Text.TrimEnd() == (characterBullet ? "*" : "7."));
        var body = Assert.Single(spans, span => span.Text == "Separate marker");
        Assert.Contains("Times", marker.BaseFont ?? string.Empty, StringComparison.Ordinal);
        Assert.Equal(11D, marker.FontSize);
        Assert.Contains("Helvetica", body.BaseFont ?? string.Empty, StringComparison.Ordinal);
        Assert.Equal(12D, body.FontSize);
        Assert.NotEqual(marker.FontResource, body.FontResource);
        Assert.True(marker.X < body.X);
    }

    [Theory]
    [InlineData(false, false, 10)]
    [InlineData(true, false, 12)]
    [InlineData(false, true, 14)]
    public void PDF_table_marker_percent_uses_effective_row_font_default(bool header, bool footer, int expectedSize) {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();

        // Leave text size unspecified so the PDF table style supplies row defaults.
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        foreach (var style in new[] {
            presentation.PresentationPartRef.Root.Child(p, "defaultTextStyle"),
            master.Root.Child(p, "txStyles").Child(p, "otherStyle")
        }) {
            foreach (var defaults in style.ContentDescendants(a, "defRPr")) defaults.SetAttribute("sz", null);
        }
        presentation.PresentationPartRef.MarkEdited();
        master.MarkEdited();
        presentation.ClearThemeTextDefaults();
        var table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) });
        table.FirstRow = header;
        table.LastRow = footer;
        var paragraph = table.GetCell(0, 0).Paragraphs[0];
        paragraph.Text = "Inherited body size";
        paragraph.Numbered(PowerPointNumberingScheme.ArabicPeriod, 7);
        paragraph.BulletSizePercent(50);
        var options = new PowerPointPdfExportOptions { PdfOptions = new PdfCore.PdfCreateOptions {
            DefaultTableStyle = new PdfCore.PdfTableStyle { FontSize = global::OfficeIMO.OfficeLength.Points(20), HeaderFontSize = global::OfficeIMO.OfficeLength.Points(24), FooterFontSize = global::OfficeIMO.OfficeLength.Points(28) }
        }};
        byte[] bytes = presentation.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var spans = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0].GetTextSpans();
        var marker = Assert.Single(spans, span => span.Text.TrimEnd() == "7.");
        Assert.Equal((double)expectedSize, marker.FontSize);
        var body = Assert.Single(spans, span => span.Text == "Inherited body size");
        Assert.Equal(expectedSize * 2D, body.FontSize);
    }

    private static void AssertNumberedItemsInOrder(string text) {
        int previousEnd = 0;
        foreach (string item in ExpectedItems()) {
            int position = text.IndexOf(item, previousEnd, StringComparison.Ordinal);
            Assert.True(position >= previousEnd, "Missing or out-of-order numbered PDF item: " + item + "\n" + text);
            previousEnd = position + item.Length;
        }
    }

    private static string[] ExpectedItems() => new[] { "7. Item 0", "1. Item 1", "1. Item 2",
        "2. Item 3", "1. Item 4", "8. Item 5", "5. Item 6", "6. Item 7", "9. Item 8", "1. Item 9" };

    private static void AddNestedItems(PowerPointSlide slide, bool tableCell) {
        var box = tableCell ? null : slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(560),global::OfficeIMO.OfficeLength.Points(450));
        var cell = tableCell ? slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(560), Height = global::OfficeIMO.OfficeLength.Points(450) }).GetCell(0, 0) : null;
        if (box != null) box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (cell != null) cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        int[] levels = { 0, 1, 2, 1, 2, 0, 1, 1, 0, 1 };
        int?[] starts = { 7, 1, 1, null, null, null, 5, null, null, null };
        for (int index = 0; index < levels.Length; index++) {
            var paragraph = index == 0 ? box?.Paragraphs[0] ?? cell!.Paragraphs[0]
                : box?.AddParagraph() ?? cell!.AddParagraph();
            paragraph.Text = "Item " + index;
            paragraph.Level = levels[index];
            if (starts[index] is int start) paragraph.Numbered(PowerPointNumberingScheme.ArabicPeriod, start);
            else paragraph.Numbered(PowerPointNumberingScheme.ArabicPeriod);
        }
    }
}
