using OfficeIMO.Drawing;
using System.Globalization;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentTextFormattingTests {
    [Fact]
    public void DecorationBooleanStateHonorsExplicitNoneLineCounts() {
        OdtDocument document = OdtDocument.Create();
        OdtSpan span = document.AddParagraph().AddRun("Disabled decorations");
        span.UnderlineStyle = OfficeTextDecorationStyle.None;
        span.StrikethroughStyle = OfficeTextDecorationStyle.None;

        Assert.False(span.Underline);
        Assert.False(span.Strikethrough);

        span.Underline = true;
        span.Strikethrough = true;

        Assert.True(span.Underline);
        Assert.Equal(OfficeTextDecorationStyle.Single, span.UnderlineStyle);
        Assert.True(span.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Single, span.StrikethroughStyle);
    }

    [Fact]
    public void AWidthWithoutALineChangesTheLineOfTheParentStyle() {
        OdtDocument document = OdtDocument.Create();
        XName text = OdfNamespaces.Style + "text-properties", width = OdfNamespaces.Style + "text-underline-width";
        document.Styles.CreateNamed("Lined", OdfStyleFamily.Text).UnderlineStyle = OfficeTextDecorationStyle.Single;
        OdfStyle bold = document.Styles.CreateNamed("LinedBold", OdfStyleFamily.Text, "Lined"), alone = document.Styles.CreateNamed("Bold", OdfStyleFamily.Text);
        bold.SetProperty(text, width, "bold"); alone.SetProperty(text, width, "bold");

        Assert.Equal(OfficeTextDecorationStyle.Thick, bold.UnderlineStyle);
        Assert.Null(alone.UnderlineStyle);
    }

    [Fact]
    public void AnOutlineLevelTakesItsSizeFromTheNearestStyle() {
        OdpDocument document = OdpDocument.Create();
        document.Styles.CreateNamed("Base", OdfStyleFamily.Presentation).FontSize = OfficeLength.Points(20);
        document.Styles.CreateNamed("Deck-outline1", OdfStyleFamily.Presentation, "Base").FontSize = OfficeLength.Points(32);
        document.Styles.CreateNamed("Deck-outline2", OdfStyleFamily.Presentation, "Deck-outline1");
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        var frame = new XElement(OdfNamespaces.Draw + "frame", new XAttribute(OdfNamespaces.Presentation + "class", "outline"), new XAttribute(OdfNamespaces.Presentation + "style-name", "Deck-outline1"),
            new XElement(OdfNamespaces.Text + "list", new XElement(OdfNamespaces.Text + "list-item", new XElement(OdfNamespaces.Text + "list", new XElement(OdfNamespaces.Text + "list-item", paragraph)))));

        Assert.Equal(OfficeLength.Points(32), OdfTextStyleResolver.ResolveShape(document.Styles, paragraph, frame, "content.xml").Select(style => style.FontSize).First(size => size != null));
        Assert.Equal(new[] { "Deck-outline2", "Deck-outline1", "Base" }, OdfTextStyleResolver.ResolveShape(document.Styles, paragraph, frame, "content.xml").Select(style => style.Name));
    }

    [Fact]
    public void AccountingDecorationsHaveNoOpenDocumentForm() {
        OdtSpan span = OdtDocument.Create().AddParagraph().AddRun("Total");

        Assert.Throws<ArgumentOutOfRangeException>(() => span.UnderlineStyle = OfficeTextDecorationStyle.DoubleAccounting);
        Assert.Null(span.UnderlineStyle);
    }

    [Fact]
    public void OdtSpanNativeDecorationScriptAndCaseStylesRoundTrip() {
        OdtDocument document = OdtDocument.Create();
        OdtSpan span = document.AddParagraph().AddRun("Styled");
        span.Bold = true;
        span.Italic = true;
        span.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
        span.StrikethroughStyle = OfficeTextDecorationStyle.Dotted;
        span.Baseline = OfficeTextBaseline.Superscript;
        span.TextCase = OfficeTextCase.Uppercase;
        span.SmallCaps = true;
        span.FontFamily = "Liberation Sans";
        span.FontSize = OfficeLength.Parse("14pt");
        span.Color = OfficeColor.Parse("#336699");
        span.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.ToggleCase);

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(document.ToBytes()));
        OdtSpan actual = reopened.Paragraphs.Single().Spans.Single();
        Assert.Equal("sTYLED", actual.Text);
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.True(actual.Underline);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, actual.UnderlineStyle);
        Assert.True(actual.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Dotted, actual.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, actual.Baseline);
        Assert.Equal(OfficeTextCase.Uppercase, actual.TextCase);
        Assert.True(actual.SmallCaps);
        Assert.Equal("Liberation Sans", actual.FontFamily);
        Assert.Equal(OfficeLength.Parse("14pt"), actual.FontSize);
        Assert.Equal(OfficeColor.Parse("#336699"), actual.Color);
    }

    [Fact]
    public void OdpRunNativeDecorationScriptAndCaseStylesRoundTrip() {
        OdpDocument document = OdpDocument.Create();
        OdpTextBox textBox = document.AddSlide("Text")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Text");
        OdpRun run = textBox.AddParagraph().AddRun("Styled");
        run.UnderlineStyle = OfficeTextDecorationStyle.DotDashHeavy;
        run.StrikethroughStyle = OfficeTextDecorationStyle.Wavy;
        run.Baseline = OfficeTextBaseline.Subscript;
        run.TextCase = OfficeTextCase.Lowercase;
        run.SmallCaps = true;

        OdpDocument reopened = OdpDocument.Load(new MemoryStream(document.ToBytes()));
        OdpRun actual = Assert.Single(Assert.IsType<OdpTextBox>(Assert.Single(reopened.Slides[0].Shapes))
            .Paragraphs.Single().Runs);
        Assert.Equal(OfficeTextDecorationStyle.DotDashHeavy, actual.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, actual.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Subscript, actual.Baseline);
        Assert.Equal(OfficeTextCase.Lowercase, actual.TextCase);
        Assert.True(actual.SmallCaps);
    }

    [Fact]
    public void OdsCellNativeDecorationScriptAndCaseStylesRoundTrip() {
        OdsDocument document = OdsDocument.Create();
        OdsCell cell = document.AddSheet("Text").Cell(0, 0);
        cell.Text("Styled");
        cell.UnderlineStyle = OfficeTextDecorationStyle.Words;
        cell.StrikethroughStyle = OfficeTextDecorationStyle.DashedLong;
        cell.Baseline = OfficeTextBaseline.Superscript;
        cell.TextCase = OfficeTextCase.Capitalize;
        cell.SmallCaps = true;

        OdsDocument reopened = OdsDocument.Load(new MemoryStream(document.ToBytes()));
        OdsCell actual = reopened.Sheets.Single().Cell(0, 0);
        Assert.Equal(OfficeTextDecorationStyle.Words, actual.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.DashedLong, actual.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, actual.Baseline);
        Assert.Equal(OfficeTextCase.Capitalize, actual.TextCase);
        Assert.True(actual.SmallCaps);
    }

    [Fact]
    public void ParagraphCaseTransformsPreserveRunsAndHyperlinks() {
        OdtDocument odt = OdtDocument.Create();
        OdtParagraph odtParagraph = odt.AddParagraph().AddText("Plain ");
        OdtSpan odtSpan = odtParagraph.AddRun("Styled ");
        odtSpan.Bold = true;
        odtParagraph.AddHyperlink("Link", "https://example.test/odt");
        odtParagraph.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.Uppercase, CultureInfo.InvariantCulture);

        OdtDocument reopenedOdt = OdtDocument.Load(new MemoryStream(odt.ToBytes()));
        OdtParagraph actualOdt = Assert.Single(reopenedOdt.Paragraphs);
        Assert.Equal("PLAIN STYLED LINK", actualOdt.Text);
        Assert.True(Assert.Single(actualOdt.Spans).Bold);
        Assert.Equal("https://example.test/odt", Assert.Single(actualOdt.Hyperlinks).Href);

        OdpDocument odp = OdpDocument.Create();
        OdpParagraph odpParagraph = odp.AddSlide("Case")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Case")
            .AddParagraph("Plain ");
        OdpRun odpRun = odpParagraph.AddRun("Styled ");
        odpRun.Italic = true;
        odpParagraph.AddHyperlink("Link", "https://example.test/odp");
        odpParagraph.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.Uppercase, CultureInfo.InvariantCulture);

        OdpDocument reopenedOdp = OdpDocument.Load(new MemoryStream(odp.ToBytes()));
        OdpParagraph actualOdp = Assert.IsType<OdpTextBox>(Assert.Single(reopenedOdp.Slides[0].Shapes))
            .Paragraphs.Single();
        Assert.Equal("PLAIN STYLED LINK", actualOdp.Text);
        Assert.True(Assert.Single(actualOdp.Runs).Italic);
        Assert.Equal("https://example.test/odp", Assert.Single(actualOdp.InlineNodes,
            node => node.Kind == OdpInlineNodeKind.Hyperlink).Hyperlink!.Href);
    }

    [Fact]
    public void ContextualCaseTransformsContinueAcrossInlineNodeBoundaries() {
        OdtDocument odt = OdtDocument.Create();
        OdtParagraph odtParagraph = odt.AddParagraph().AddText("mi");
        OdtSpan odtSpan = odtParagraph.AddRun("XED ti");
        odtSpan.Bold = true;
        odtParagraph.AddHyperlink("TLE", "https://example.test/title");
        odtParagraph.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.TitleCase, CultureInfo.InvariantCulture);

        OdtParagraph actualOdt = Assert.Single(OdtDocument.Load(new MemoryStream(odt.ToBytes())).Paragraphs);
        Assert.Equal("Mixed Title", actualOdt.Text);
        Assert.True(Assert.Single(actualOdt.Spans).Bold);
        Assert.Equal("https://example.test/title", Assert.Single(actualOdt.Hyperlinks).Href);

        OdpDocument odp = OdpDocument.Create();
        OdpParagraph odpParagraph = odp.AddSlide("Case")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Case")
            .AddParagraph("he");
        OdpRun odpRun = odpParagraph.AddRun("LLO. w");
        odpRun.Italic = true;
        odpParagraph.AddHyperlink("ORLD", "https://example.test/sentence");
        odpParagraph.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.SentenceCase, CultureInfo.InvariantCulture);

        OdpParagraph actualOdp = Assert.IsType<OdpTextBox>(Assert.Single(
            OdpDocument.Load(new MemoryStream(odp.ToBytes())).Slides[0].Shapes)).Paragraphs.Single();
        Assert.Equal("Hello. World", actualOdp.Text);
        Assert.True(Assert.Single(actualOdp.Runs).Italic);
        Assert.Equal("https://example.test/sentence", Assert.Single(actualOdp.InlineNodes,
            node => node.Kind == OdpInlineNodeKind.Hyperlink).Hyperlink!.Href);
    }

    [Fact]
    public void ParagraphCaseTransformsExcludeAnnotationsAndEmbeddedObjectMetadata() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph paragraph = document.AddParagraph().AddText("hELLO ");
        var annotation = new XElement(OdfNamespaces.Office + "annotation",
            new XElement(OdfNamespaces.Dc + "creator", "aUTHOR"),
            new XElement(OdfNamespaces.Text + "p", "nOTE."));
        var embeddedObject = new XElement(OdfNamespaces.Draw + "object",
            new XElement(OdfNamespaces.Office + "binary-data", "mETADATA."));
        paragraph.Element.Add(annotation, embeddedObject);
        OdtSpan trailing = paragraph.AddRun("wORLD");

        paragraph.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.SentenceCase, CultureInfo.InvariantCulture);

        Assert.Equal("Hello", Assert.IsType<XText>(paragraph.Element.FirstNode).Value);
        Assert.Equal(OdfNamespaces.Text + "s", paragraph.Element.Elements().First().Name);
        Assert.Equal("world", trailing.Text);
        Assert.Equal("aUTHOR", annotation.Element(OdfNamespaces.Dc + "creator")!.Value);
        Assert.Equal("nOTE.", annotation.Element(OdfNamespaces.Text + "p")!.Value);
        Assert.Equal("mETADATA.", embeddedObject.Descendants(OdfNamespaces.Office + "binary-data").Single().Value);
    }

    [Fact]
    public void PercentageTextPositionsMapToNativeBaselineValues() {
        OdtDocument document = OdtDocument.Create();
        OdtParagraph paragraph = document.AddParagraph();
        OdtSpan raised = paragraph.AddRun("raised");
        OdtSpan lowered = paragraph.AddRun("lowered");
        OdtSpan normal = paragraph.AddRun("normal");
        raised.Baseline = OfficeTextBaseline.Normal;
        lowered.Baseline = OfficeTextBaseline.Normal;
        normal.Baseline = OfficeTextBaseline.Superscript;

        OdfStyle raisedStyle = document.Styles.FindInPart(OdfStyleFamily.Text, raised.StyleName!, "content.xml")!;
        OdfStyle loweredStyle = document.Styles.FindInPart(OdfStyleFamily.Text, lowered.StyleName!, "content.xml")!;
        OdfStyle normalStyle = document.Styles.FindInPart(OdfStyleFamily.Text, normal.StyleName!, "content.xml")!;
        raisedStyle.TextProperties!.SetAttributeValue(OdfNamespaces.Style + "text-position", "33% 58%");
        loweredStyle.TextProperties!.SetAttributeValue(OdfNamespaces.Style + "text-position", "-25% 58%");
        normalStyle.TextProperties!.SetAttributeValue(OdfNamespaces.Style + "text-position", "0% 100%");

        OdtParagraph actual = Assert.Single(OdtDocument.Load(new MemoryStream(document.ToBytes())).Paragraphs);
        Assert.Equal(OfficeTextBaseline.Superscript, actual.Spans[0].Baseline);
        Assert.Equal(OfficeTextBaseline.Subscript, actual.Spans[1].Baseline);
        Assert.Equal(OfficeTextBaseline.Normal, actual.Spans[2].Baseline);
    }
}
