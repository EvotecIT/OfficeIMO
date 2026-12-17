using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointNativeTextBoundaryTests {
    [Theory]
    [InlineData(false, 18)]
    [InlineData(true, 18)]
    [InlineData(false, 24)]
    [InlineData(true, 24)]
    public void CondensedTableTextRemainsVisibleWhenTheCellGrowsToFit(bool rich, double height) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var slide = presentation.AddSlide();
        var table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(height) });
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(height));
        var cell = table.GetCell(0, 0);
        cell.Text = "gypsy"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        cell.PaddingTop = cell.PaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        cell.Paragraphs[0].LineSpacing = OfficeLineSpacing.Multiple(.75D);
        cell.Paragraphs[0].Runs[0].Bold = rich;
        var result = presentation.ConvertToPdfWithEvidence();
        var span = Assert.Single(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).Pages[0].GetTextSpans(),
            span => span.Text.Contains("gypsy", StringComparison.Ordinal));
        Assert.True(span.IsVisible);
        Assert.Equal(24D, span.FontSize);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "table-cell-overflow");
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void CondensedTextReportsPaintBeyondItsFrame(bool rich, bool precedingParagraph) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox(precedingParagraph ? "FIRST" : "gypsy",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(precedingParagraph ? 36 : 18));
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24); box.FontFamily = "Helvetica";
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        if (precedingParagraph) box.AddParagraph("gypsy");
        foreach (var paragraph in box.Paragraphs) {
            paragraph.LineSpacing = OfficeLineSpacing.Multiple(.75D);
            paragraph.Runs[0].Bold = rich;
        }
        var result = presentation.ConvertToPdfWithEvidence();
        var warning = Assert.Single(result.Warnings, warning => warning.Code == "text-box-overflow");
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.Overflow, warning.LayoutDiagnostic!.Kind);
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        Assert.Contains(PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0].GetTextSpans(),
            span => span.Text.Contains("gypsy", StringComparison.Ordinal) && span.IsVisible);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FirstLineTallerThanItsTextFrameRemainsVisibleAndReportsBoundedOverflow(bool rich) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = presentation.AddSlide().AddTextBox("TALL",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(150),global::OfficeIMO.OfficeLength.Points(10));
        box.FontSize = global::OfficeIMO.OfficeLength.Points(32);
        box.Paragraphs[0].Runs[0].Underline = rich;
        var result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        });
        var warning = Assert.Single(result.Warnings, warning => warning.Code == "text-box-overflow");
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.Overflow, warning.LayoutDiagnostic!.Kind);
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        Assert.True(warning.LayoutDiagnostic.HasBounds);
        var span = Assert.Single(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).Pages[0].GetTextSpans(),
            span => span.Text.Contains("TALL", StringComparison.Ordinal));
        Assert.True(span.IsVisible);
        Assert.Equal(32D, span.FontSize);
    }

    [Fact]
    public void TableCellGrowthRetainsTheCompleteParagraph() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(140), Height = global::OfficeIMO.OfficeLength.Points(40) });
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(40));
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        cell.Text = "VISIBLE alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu TAIL";
        cell.Paragraphs[0].Bullet('*');
        var result = presentation.ConvertToPdfWithEvidence();
        var spans = PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0].GetTextSpans();
        string text = string.Concat(spans.Select(span => span.Text));
        Assert.Contains("VISIBLE", text);
        Assert.Contains("TAIL", text);
        Assert.DoesNotContain("...", text);
        Assert.All(spans, span => Assert.True(span.IsVisible));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "table-cell-overflow");
    }

    [Theory]
    [InlineData("bullet")]
    [InlineData("alignment")]
    [InlineData("spacing")]
    public void OverflowingParagraphsRetainTheirTailAndFollowingParagraphs(string flow) {
        var fonts = new OfficeFontFaceCollection().Add("BoundaryFont",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont());
        var profile = new OfficeRenderingProfile("native-overflow", fonts);
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(360));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox box = slide.AddTextBox(
            "VISIBLE alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron TAIL",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(40));
        box.FontFamily = "BoundaryFont";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (flow == "bullet") box.Paragraphs[0].Bullet('*');
        else {
            PowerPointParagraph next = box.AddParagraph("LATER");
            if (flow == "alignment") next.Alignment = OfficeAlignment.Right;
            else box.Paragraphs[0].SpacingAfter(global::OfficeIMO.OfficeLength.Points(4));
        }
        var result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions().RenderingProfile(profile));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        string pdfText = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("VISIBLE", pdfText);
        Assert.Contains("TAIL", pdfText);
        if (flow != "bullet") Assert.Contains("LATER", pdfText);
        Assert.DoesNotContain("...", pdfText);
        var warning = Assert.Single(result.Warnings, warning => warning.Code == "text-box-overflow");
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        var spans = PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0].GetTextSpans();
        var tail = Assert.Single(spans, span => span.Text.Contains("TAIL", StringComparison.Ordinal));
        Assert.True(tail.IsVisible);
        Assert.True(360D - tail.Y > 60D);
        if (flow != "bullet") {
            var later = Assert.Single(spans, span => span.Text.Contains("LATER", StringComparison.Ordinal));
            Assert.True(later.IsVisible);
            Assert.True(later.Y < tail.Y);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PlainAndRichTextOverflowRetainsTheCompleteText(bool rich) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = presentation.AddSlide().AddTextBox("VISIBLE alpha beta gamma delta epsilon TAIL",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(90),global::OfficeIMO.OfficeLength.Points(23));
        box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        box.Paragraphs[0].Runs[0].Underline = rich;
        var result = presentation.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions { PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() } });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("VISIBLE", text);
        Assert.Contains("TAIL", text);
        Assert.DoesNotContain("...", text);
        var warning = Assert.Single(result.Warnings, warning => warning.Code == "text-box-overflow");
        Assert.Equal(PdfCore.PdfLayoutDiagnosticKind.Overflow, warning.LayoutDiagnostic!.Kind);
        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        Assert.True(warning.LayoutDiagnostic.HasBounds);
    }

    [Theory]
    [InlineData("plain")]
    [InlineData("rich")]
    [InlineData("paragraph")]
    public void ConfiguredFallbackFontsApplyToUnstyledGlyphsButPreserveAuthoredFonts(string flow) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();

        // Exercise the configured PDF fallback without inherited font choices.
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        foreach (var style in new[] {
            presentation.PresentationPartRef.Root.Child(p, "defaultTextStyle"),
            master.Root.Child(p, "txStyles").Child(p, "otherStyle")
        }) {
            foreach (var defaults in style.ContentDescendants(a, "defRPr")) {
                defaults.RemoveChildren(a, "latin");
                defaults.RemoveChildren(a, "ea");
                defaults.RemoveChildren(a, "cs");
            }
        }
        presentation.PresentationPartRef.MarkEdited();
        master.MarkEdited();
        presentation.ClearThemeTextDefaults();
        PowerPointTextBox box = slide.AddTextBox("DEFAULT",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(80));
        box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (flow == "rich") box.Paragraphs[0].Runs[0].Underline = true;
        if (flow == "paragraph") box.Paragraphs[0].Bullet('*');
        PowerPointTextBox authored = slide.AddTextBox("AUTHORED",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(50));
        authored.FontFamily = "Courier";
        authored.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { FontFamily = "serif", ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        string text = string.Concat(letters.Select(letter => letter.Value));
        int defaultIndex = text.IndexOf("DEFAULT", StringComparison.Ordinal);
        int authoredIndex = text.IndexOf("AUTHORED", StringComparison.Ordinal);
        Assert.True(defaultIndex >= 0 && authoredIndex >= 0, text);
        Assert.Contains("Times", letters[defaultIndex].FontName, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Courier", letters[authoredIndex].FontName, StringComparison.OrdinalIgnoreCase);
    }
}
