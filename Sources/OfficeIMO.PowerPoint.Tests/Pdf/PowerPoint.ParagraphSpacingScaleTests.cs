using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointParagraphSpacingScaleTests {
    [Theory]
    [InlineData("spcPct", 100000)]
    [InlineData("spcPts", 2400)]
    public void GroupScaleAppliesOnceToParagraphSpacing(string kind, int value) {
        double plain = LineDistance(kind, value, scale: 1);
        Assert.InRange(plain, 47.9D, 48.1D); // One 24 pt line and 24 pt of spacing, both for 20 pt text.
        Assert.InRange(LineDistance(kind, value, scale: 2), 2D * plain - 0.2D, 2D * plain + 0.2D);
    }

    [Fact]
    public void ParagraphPastTheLayoutLimitIsReportedInsteadOfFailing() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        string text = string.Concat(Enumerable.Repeat("word ", OfficeTextLayoutEngine.MaximumLayoutTextCharacters / 5 + 1));
        PowerPointTextBox box = presentation.AddSlide().AddTextBox(text, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(600), OfficeLength.Points(400));
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeDrawing drawing = PowerPointSlideImageRenderer.CreateTextBoxDrawing(box, 600, 400, diagnostics,
            (value, size, _, _) => (value?.Length ?? 0) * size * 0.5D, "Helvetica");

        Assert.NotEmpty(drawing.Elements);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == "powerpoint-text-layout-limit");
    }

    private static double LineDistance(string kind, int value, int scale) {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeLength.Points(600), OfficeLength.Points(400));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox box = slide.AddTextBox("First", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(150));
        box.AddParagraph("Second");
        box.FontSize = OfficeLength.Points(20);
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        PowerPointParagraph second = box.Paragraphs[1];
        second.SpacingBefore = OfficeLength.Points(1);
        OfficeXmlNode spacing = second.Element.Child(a, "pPr").Child(a, "spcBef");
        spacing.RemoveChildren(a, "spcPts");
        spacing.Append(spacing.CreateElement(a, kind)).SetInt32Attribute("val", value);

        PowerPointAutoShape anchor = slide.AddRectangle(OfficeLength.Points(230), OfficeLength.Points(20), OfficeLength.Points(10), OfficeLength.Points(10));
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { box, anchor }, "Scaled text");
        OfficeXmlNode transform = group.XmlElement.Child(p, "grpSpPr").Child(a, "xfrm");
        foreach (string side in new[] { "cx", "cy" })
            transform.Child(a, "ext").SetInt64Attribute(side, scale * transform.Child(a, "chExt").Int64Attribute(side)!.Value);
        slide.PartRef.MarkEdited();

        var spans = slide.CreateVisualSnapshot().TextSpans;
        return Math.Abs(spans.Single(span => span.Text == "Second").Y - spans.Single(span => span.Text == "First").Y);
    }
}
