using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

// Every @font-face rule carries a whole font program, so SVG export embeds only the faces its text can select.
public sealed class DrawingSvgEmbeddedFontFaceTests {
    private const OfficeFontStyle BoldItalic = OfficeFontStyle.Bold | OfficeFontStyle.Italic;
    private static readonly OfficeFontStyle[] FourFaces = { OfficeFontStyle.Regular, OfficeFontStyle.Bold, OfficeFontStyle.Italic, BoldItalic };

    [Theory]
    [InlineData(OfficeFontStyle.Regular, "Body 400 normal")]
    [InlineData(OfficeFontStyle.Bold, "Body 700 normal")]
    [InlineData(OfficeFontStyle.Italic, "Body 400 italic")]
    [InlineData(BoldItalic, "Body 700 italic")]
    public void TextEmbedsOnlyTheFaceItsStyleSelects(OfficeFontStyle style, string expected) {
        OfficeDrawing drawing = CreateDrawing(FourFaces);
        drawing.AddText("Quarterly review", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, style));

        Assert.Equal(new[] { expected }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    [Fact]
    public void RichTextEmbedsTheFaceOfEachRun() {
        OfficeDrawing drawing = CreateDrawing(FourFaces);
        drawing.AddRichText(new[] {
            new OfficeRichTextRun("Regular and ", OfficeLength.Points(12), OfficeColor.Black, fontFamily: "Body"),
            new OfficeRichTextRun("bold italic", OfficeLength.Points(12), OfficeColor.Black, bold: true, italic: true, fontFamily: "Body")
        }, 2, 2, 300, 40);

        Assert.Equal(new[] { "Body 400 normal", "Body 700 italic" }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    // A viewer that lacks the requested style draws from the face CSS matching selects instead.
    [Theory]
    [InlineData(new[] { OfficeFontStyle.Regular, OfficeFontStyle.Bold }, OfficeFontStyle.Italic, "Body 400 normal")]
    [InlineData(new[] { OfficeFontStyle.Regular, OfficeFontStyle.Bold, OfficeFontStyle.Italic }, BoldItalic, "Body 400 italic")]
    [InlineData(new[] { OfficeFontStyle.Bold, OfficeFontStyle.Italic }, OfficeFontStyle.Regular, "Body 700 normal")]
    public void MissingStyleEmbedsTheFaceTheViewerDrawsFrom(OfficeFontStyle[] faces, OfficeFontStyle style, string expected) {
        OfficeDrawing drawing = CreateDrawing(faces);
        drawing.AddText("Quarterly review", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, style));

        Assert.Equal(new[] { expected }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    [Fact]
    public void RestrictedFaceLeavesTheNearestEmbeddableFace() {
        var drawing = new OfficeDrawing(320, 80);
        drawing.Fonts.Add("Body", Face(OfficeFontStyle.Regular))
            .Add("Body", DrawingFontEmbeddingPermissionsTests.WithFsType(Face(OfficeFontStyle.Bold), 0x0002), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .Add("Body", Face(OfficeFontStyle.Italic), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic));
        drawing.AddText("Quarterly review", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, OfficeFontStyle.Bold));

        // The bold face has no rule, so the viewer draws bold text from the regular face.
        Assert.Equal(new[] { "Body 400 normal" }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    // The nearest face lacks the letter and the next one may not be embedded, so the face that supplies it is kept.
    [Fact]
    public void RestrictedFaceDoesNotHideAnEmbeddableFaceThatHasTheGlyph() {
        var drawing = new OfficeDrawing(320, 80);
        drawing.Fonts.Add("Body", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular)
            .Add("Body", DrawingFontEmbeddingPermissionsTests.WithFsType(Face(OfficeFontStyle.Bold), 0x0002), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .Add("Body", Face(OfficeFontStyle.Italic), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic));
        drawing.AddText("AB", 2, 2, 200, 30, new OfficeFontInfo("Body", 12));

        Assert.Equal(new[] { "Body 400 normal", "Body 400 italic" }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    [Fact]
    public void RelativeWeightCountsFromTheParentElement() {
        var fonts = new OfficeFontFaceCollection();
        foreach (int weight in new[] { 100, 400, 700 }) {
            fonts.Add("Body", Face(OfficeFontStyle.Regular), new OfficeFontFaceDescriptor(weight, 100D, OfficeFontSlant.Normal, 0D));
        }
        var usage = new OfficeDrawingSvgExporter.SvgFontUsage(fonts);

        usage.Observe(XElement.Parse("<text font-family=\"Body\" font-weight=\"700\" style=\"font-weight:lighter\">Review</text>"));

        Assert.Equal(new[] { 100 }, fonts.Faces.Where(usage.Contains).Select(face => face.Descriptor.Weight));
    }

    [Fact]
    public void RangedFaceKeepsItsResourceAndFamilyRules() {
        byte[] font = ManagedTextShapingTestAssets.CreateFont('A');
        Assert.True(OfficeFontUnicodeRangeSet.TryParseCss("U+0000-007F", out OfficeFontUnicodeRangeSet? latin));
        var drawing = new OfficeDrawing(120, 30);
        drawing.Fonts.Add("Scoped", font, OfficeFontFaceDescriptor.Regular, latin!)
            .Add("Scoped", font, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold), latin!);
        drawing.AddText("A", 0, 0, 120, 30, new OfficeFontInfo("Scoped", 12));
        string resourceFamily = drawing.Fonts.Faces[0].ResourceFamilyName;

        string[] faces = EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing));

        Assert.NotEqual("Scoped", resourceFamily);
        Assert.Equal(new[] { resourceFamily + " 400 normal", "Scoped 400 normal U+0-7F" }, faces);
    }

    [Fact]
    public void AliasAndFallbackFamiliesKeepTheFaceTheirTextSelects() {
        byte[] latin = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] hebrew = ManagedTextShapingTestAssets.CreateFont(0x05D0);
        OfficeFontFaceDescriptor bold = OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold);
        var drawing = new OfficeDrawing(120, 30);
        drawing.Fonts.Add("Latin", latin).Add("Latin", latin, bold).AddAlias("Heading", "Latin")
            .Add("Hebrew", hebrew).Add("Hebrew", hebrew, bold);
        drawing.AddText("A\u05D0", 0, 0, 120, 30, new OfficeFontInfo("Heading, Hebrew", 12, OfficeFontStyle.Bold));

        Assert.Equal(new[] { "Heading 700 normal", "Hebrew 700 normal" }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    [Fact]
    public void VariableFontFallbackRunsEmbedTheFacesTheyName() {
        var drawing = new OfficeDrawing(320, 80);
        drawing.Fonts.FontVariationResolver = request => request.FamilyName == "Flex"
            ? new Dictionary<string, float> { ["wght"] = (request.Style & OfficeFontStyle.Bold) != 0 ? 700F : 400F }
            : null;
        byte[] flex = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "RobotoFlex.ttf"));
        drawing.Fonts.Add("Flex", flex).Add("Flex", flex, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .Add("Han", DrawingFontEmbeddingPermissionsTests.Font()).AddFallbackFamily("Han");
        drawing.AddText("A\u6C38", 2, 2, 200, 30, new OfficeFontInfo("Flex", 12));

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);

        Assert.Contains("font-variation-settings", svg, StringComparison.Ordinal);
        Assert.Equal(new[] { "Flex 400 normal", "Han 400 normal" }, EmbeddedFaces(svg));
    }

    [Fact]
    public void TextDrawnAsPathsNeedsNoEmbeddedFace() {
        OfficeDrawing drawing = CreateDrawing(FourFaces);
        drawing.SvgTextAsPaths = true;
        drawing.AddText("Outlined", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, OfficeFontStyle.Italic));
        // Decorated text stays a text element, so it still needs its face.
        drawing.AddText("Underlined", 2, 40, 200, 30, new OfficeFontInfo("Body", 12, OfficeFontStyle.Bold | OfficeFontStyle.Underline));

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);

        Assert.Single(XElement.Parse(svg).Descendants(), element => element.Name.LocalName == "text");
        Assert.Equal(new[] { "Body 700 normal" }, EmbeddedFaces(svg));
    }

    [Fact]
    public void GroupsEffectsAndMasksEmbedTheFacesOfTheirText() {
        OfficeDrawing group = CreateDrawing(FourFaces);
        group.AddText("Grouped", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, OfficeFontStyle.Bold));
        OfficeDrawing content = CreateDrawing(FourFaces);
        content.AddText("Composited", 2, 2, 200, 30, new OfficeFontInfo("Body", 12));
        OfficeDrawing mask = CreateDrawing(FourFaces);
        mask.AddText("Masked", 2, 2, 200, 30, new OfficeFontInfo("Body", 12, OfficeFontStyle.Italic));
        var drawing = new OfficeDrawing(320, 160);
        drawing.AddDrawing(group, 0, 0)
            .AddEffectDrawing(content, OfficeTransform.Translate(0, 80), OfficeBlendMode.Normal, new OfficeDrawingSoftMask(mask));

        Assert.Equal(new[] { "Body 400 normal", "Body 700 normal", "Body 400 italic" }, EmbeddedFaces(OfficeDrawingSvgExporter.ToSvg(drawing)));
    }

    private static OfficeDrawing CreateDrawing(OfficeFontStyle[] styles) {
        var drawing = new OfficeDrawing(320, 80);
        foreach (OfficeFontStyle style in styles) drawing.Fonts.Add("Body", Face(style), OfficeFontFaceDescriptor.FromStyle(style));
        return drawing;
    }

    private static byte[] Face(OfficeFontStyle style) {
        string name = style switch {
            OfficeFontStyle.Bold => "Bold",
            OfficeFontStyle.Italic => "Italic",
            BoldItalic => "BoldItalic",
            _ => "Regular"
        };
        return File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-" + name + ".ttf"));
    }

    // Family, weight, style and any unicode-range of each @font-face rule, in document order.
    private static string[] EmbeddedFaces(string svg) =>
        Regex.Matches(svg, "@font-face\\{font-family:\"([^\"]*)\";src:url\\(data:font/ttf;base64,[^)]*\\) format\\(\"truetype\"\\);"
                + "font-weight:(\\d+);font-stretch:[^;]*;font-style:([^;}]*)(?:;unicode-range:([^;}]*))?;\\}")
            .Cast<Match>()
            .Select(match => (match.Groups[1].Value + " " + match.Groups[2].Value + " " + match.Groups[3].Value + " " + match.Groups[4].Value).TrimEnd())
            .ToArray();
}
