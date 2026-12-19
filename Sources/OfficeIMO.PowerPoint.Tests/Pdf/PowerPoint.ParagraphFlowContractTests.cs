using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointParagraphFlowContractTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void EmptyParagraphOutsideTheFrameRetainsFollowingTextAndDiagnosesTextBoxOverflow(bool table, bool followingText) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        if (table) {
            var cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(60) }).GetCell(0, 0);
            cell.Text = "VISIBLE"; cell.FontFamily = "Helvetica"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(32);
            cell.AddParagraph("");
            if (followingText) cell.AddParagraph("OVERFLOW");
        } else {
            var box = slide.AddTextBox("VISIBLE",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
            box.FontFamily = "Helvetica"; box.FontSize = global::OfficeIMO.OfficeLength.Points(32);
            box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
            box.AddParagraph("");
            if (followingText) box.AddParagraph("OVERFLOW");
        }
        var result = presentation.ConvertToPdfWithEvidence();
        var page = PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0];
        Assert.True(Span(page, "VISIBLE").IsVisible);
        if (followingText) {
            Assert.True(Span(page, "OVERFLOW").IsVisible);
            Assert.True(Span(page, "VISIBLE").Y - Span(page, "OVERFLOW").Y > 60D);
        }
        if (!table) {
            var overflows = result.Warnings.Where(warning => warning.Code == "text-box-overflow").ToArray();
            Assert.Equal(followingText ? 1 : 0, overflows.Length);
            Assert.All(overflows, warning => Assert.Equal(OfficeConversionLossKind.None, warning.LossKind));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CondensedDescendersRemainVisibleBeyondTheTextBoxBoundary(bool rich) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        var box = presentation.AddSlide().AddTextBox("gypsy\nplaying\nquickly",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(40));
        box.FontSize = global::OfficeIMO.OfficeLength.Points(24); box.FontFamily = "Helvetica";
        box.TextMarginLeft = box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        box.Paragraphs[0].LineSpacing = OfficeLineSpacing.Multiple(0.75D);
        box.Paragraphs[0].Runs[0].Bold = rich;
        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var page = PdfCore.PdfReadDocument.Open(bytes).Pages[0];
        Assert.All(new[] { "gypsy", "playing", "quickly" }, text => Assert.True(Span(page, text).IsVisible));
        Assert.InRange(Span(page, "gypsy").Y - Span(page, "playing").Y, 21.5D, 21.7D);
        Assert.InRange(Span(page, "playing").Y - Span(page, "quickly").Y, 21.5D, 21.7D);
        Assert.True(page.GetPageSizeInPoints().Height - Span(page, "quickly").Y > 60D);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void CondensedParagraphLeadingSurvivesNativeRendering(bool table, bool rich, bool trailingParagraph) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        var slide = presentation.AddSlide();
        PowerPointParagraph paragraph;
        if (table) {
            var cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(160) }).GetCell(0, 0);
            cell.Text = "FIRST\nSECOND\nTHIRD"; cell.FontFamily = "Helvetica"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph = cell.Paragraphs[0];
            if (trailingParagraph) cell.AddParagraph("END");
        } else {
            var box = slide.AddTextBox("FIRST\nSECOND\nTHIRD",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(160));
            box.FontFamily = "Helvetica"; box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph = box.Paragraphs[0];
            if (trailingParagraph) box.AddParagraph("END").Alignment = OfficeAlignment.Right;
        }
        paragraph.LineSpacing = OfficeLineSpacing.Multiple(0.75D);
        if (rich) paragraph.Runs[0].Bold = true;
        var page = Read(presentation).Pages[0];
        Assert.InRange(Span(page, "FIRST").Y - Span(page, "SECOND").Y, 10.7D, 10.9D);
        Assert.InRange(Span(page, "SECOND").Y - Span(page, "THIRD").Y, 10.7D, 10.9D);
        if (trailingParagraph) Assert.True(Span(page, "THIRD").Y > Span(page, "END").Y);
    }

    [Theory]
    [InlineData("paragraph", false)]
    [InlineData("paragraph", true)]
    [InlineData("list", false)]
    [InlineData("list", true)]
    [InlineData("master", false)]
    [InlineData("master", true)]
    [InlineData("end", false)]
    [InlineData("end", true)]
    public void BlankParagraphUsesEffectiveFontSize(string source, bool differentAlignment) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        foreach (bool spacer in new[] { false, true }) {
            var box = presentation.AddSlide().AddTextBox("FIRST",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(160));
            box.FontFamily = "Helvetica"; box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            if (spacer) {
                var empty = box.AddParagraph("");
                empty.EditFixtureParagraph(markup => markup.Elements<A.Run>().Single().RunProperties = new A.RunProperties());
                empty.EditFixtureParagraph(markup => markup.RemoveAllChildren<A.EndParagraphRunProperties>());
                if (source == "end") empty.EditFixtureParagraph(markup => markup.Append(new A.EndParagraphRunProperties { FontSize = 3000 }));
                else SetDefaults(box, empty, source, new A.DefaultRunProperties { FontSize = 3000 });
            }
            var second = box.AddParagraph("SECOND");
            if (differentAlignment) second.Alignment = OfficeAlignment.Right;
        }
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.InRange(BaselineFromTop(pdf, 2, "SECOND") - BaselineFromTop(pdf, 1, "SECOND"), 35D, 37D);
    }

    [Fact]
    public void BlankTableCellParagraphRetainsItsLineAndSpacing() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        foreach (bool spacer in new[] { false, true }) {
            var cell = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(160) }).GetCell(0, 0);
            cell.Text = "FIRST"; cell.FontFamily = "Helvetica"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            if (spacer) cell.AddParagraph("").SpacingBefore(global::OfficeIMO.OfficeLength.Points(7)).SpacingAfter(global::OfficeIMO.OfficeLength.Points(11));
            cell.AddParagraph("SECOND");
        }
        var pdf = Read(presentation);
        Assert.InRange(Span(pdf.Pages[0], "SECOND").Y - Span(pdf.Pages[1], "SECOND").Y, 32D, 34D);
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("list")]
    [InlineData("master")]
    [InlineData("end")]
    public void BlankTableCellParagraphUsesEffectiveFontSize(string source) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        foreach (bool spacer in new[] { false, true }) {
            var cell = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(160) }).GetCell(0, 0);
            cell.Text = "FIRST"; cell.FontFamily = "Helvetica"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            if (spacer) {
                var empty = cell.AddParagraph("");
                empty.EditFixtureParagraph(markup => markup.RemoveAllChildren<A.Run>());
                empty.EditFixtureParagraph(markup => markup.RemoveAllChildren<A.EndParagraphRunProperties>());
                var defaults = new A.DefaultRunProperties { FontSize = 3000 };
                if (source == "end") empty.EditFixtureParagraph(markup => markup.Append(new A.EndParagraphRunProperties { FontSize = 3000 }));
                else if (source == "paragraph") empty.SetFixtureParagraphProperties(new A.ParagraphProperties(defaults));
                else if (source == "list") cell.AppendFixtureTextStyle(new A.Level1ParagraphProperties(defaults));
                else {
                    SetFixtureMasterTextDefaults(cell.Table.OwnerSlide!, defaults);
                }
            }
            cell.AddParagraph("SECOND").Runs[0].FontSize = global::OfficeIMO.OfficeLength.Points(12);
        }
        var pdf = Read(presentation);
        Assert.InRange(Span(pdf.Pages[0], "SECOND").Y - Span(pdf.Pages[1], "SECOND").Y, 35D, 37D);
    }

    [Theory]
    [InlineData("list", false)]
    [InlineData("list", true)]
    [InlineData("master", false)]
    [InlineData("master", true)]
    public void SingleEffectiveRunRetainsInheritedCapitalization(string source, bool flow) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var box = presentation.AddSlide().AddTextBox("mixed case",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(120));
        box.FontFamily = "Helvetica"; box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        if (flow) box.AddParagraph("SECOND").Alignment = OfficeAlignment.Right;
        SetDefaults(box, box.Paragraphs[0], source, new A.DefaultRunProperties { Capital = A.TextCapsValues.All });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Contains("MIXED CASE", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains("MIXED CASE", string.Concat(Read(presentation).Pages[0].GetTextSpans().Select(span => span.Text)), StringComparison.Ordinal);
    }

    private static double BaselineFromTop(UglyToad.PdfPig.PdfDocument pdf, int pageNumber, string value) {
        var page = pdf.GetPage(pageNumber);
        string text = string.Concat(page.Letters.Select(letter => letter.Value));
        return page.Height - page.Letters[text.IndexOf(value, StringComparison.Ordinal)].StartBaseLine.Y;
    }

    private static void SetDefaults(PowerPointTextBox box, PowerPointParagraph paragraph, string source, A.DefaultRunProperties defaults) {
        if (source == "paragraph") paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(defaults));
        else if (source == "list") box.AppendFixtureTextStyle(new A.Level1ParagraphProperties(defaults));
        else {
            SetFixtureMasterTextDefaults(box.OwnerSlide!, defaults);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmptyParagraphRetainsItsLineAndSpacingInPdfSpans(bool bullet) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220));
        foreach (bool spacer in new[] { false, true }) {
            var box = presentation.AddSlide().AddTextBox("FIRST",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(160));
            box.FontFamily = "Helvetica";
            box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            if (spacer) {
                var empty = box.AddParagraph("");
                empty.SpacingBefore(global::OfficeIMO.OfficeLength.Points(7));
                empty.SpacingAfter(global::OfficeIMO.OfficeLength.Points(11));
            }
            box.AddParagraph("SECOND").Alignment = OfficeAlignment.Right;
            if (bullet) box.Paragraphs[0].Bullet('*');
        }
        var pdf = Read(presentation);
        Assert.InRange(Span(pdf.Pages[0], "SECOND").Y - Span(pdf.Pages[1], "SECOND").Y, 32D, 34D);
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("list")]
    [InlineData("master")]
    public void PlainParagraphUsesItsEffectiveInheritedColor(string source) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var slide = presentation.AddSlide();
        var box = slide.AddTextBox("INHERITED",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(100));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        box.AddParagraph("SECOND").Alignment = OfficeAlignment.Right;
        var paragraph = box.Paragraphs[0];
        paragraph.Runs.Single().SetFixtureRunProperties(new A.RunProperties());
        var defaults = new A.DefaultRunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "C02060" }));
        if (source == "paragraph") paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(defaults));
        else if (source == "list") box.AppendFixtureTextStyle(new A.Level1ParagraphProperties(defaults));
        else {
            SetFixtureMasterTextDefaults(box.OwnerSlide!, defaults);
        }
        var text = Span(Read(presentation).Pages[0], "INHERITED");
        Assert.Equal(OfficeColor.FromRgb(192, 32, 96), text.Color);
    }
    private static void SetFixtureMasterTextDefaults(PowerPointSlide slide, A.DefaultRunProperties defaults) {
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        var otherStyle = master.Root.Child(p, "txStyles").Child(p, "otherStyle");
        var level = otherStyle.Child(a, "lvl1pPr");
        if (level.IsNone) level = otherStyle.Append(otherStyle.CreateElement(a, "lvl1pPr"));
        level.RemoveChildren(a, "defRPr");
        level.InsertBefore(PowerPointPackageFixture.ReadNode(defaults), level.Child(a, "extLst"));
        master.MarkEdited();
    }

    private static PdfCore.PdfReadDocument Read(PowerPointDocument presentation) =>
        PdfCore.PdfReadDocument.Open(presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

    private static PdfCore.PdfTextSpan Span(PdfCore.PdfReadPage page, string text) =>
        Assert.Single(page.GetTextSpans(), span => span.Text.Contains(text, StringComparison.Ordinal));
}
