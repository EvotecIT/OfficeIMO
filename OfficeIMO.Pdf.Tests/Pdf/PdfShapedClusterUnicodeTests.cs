using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfShapedClusterUnicodeTests {
    private const string Family = "Carlito";
    private const string Text = "ab";

    [Fact]
    public void GlyphsWithoutTextOfTheirOwnMapToTheirClusterText() {
        (int first, int second) = FindGlyphsOutsideCmap();
        // A conjunct: two glyphs for one cluster, and the shaper reports the text on the first glyph only.
        var provider = new ClusterProvider(Text, new[] {
            new OfficeShapedGlyph(first, Text, 0, advanceWidth: 500),
            Continuation(second)
        });

        byte[] bytes = CreateDocument(provider).ToBytes();

        string pdf = Encoding.ASCII.GetString(bytes);
        Assert.Contains("<" + first.ToString("X4", CultureInfo.InvariantCulture) + "> <00610062>", pdf, StringComparison.Ordinal);
        Assert.Contains("<" + second.ToString("X4", CultureInfo.InvariantCulture) + "> <00610062>", pdf, StringComparison.Ordinal);
        // ActualText still owns the cluster, so readers extract its text once.
        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        Assert.Equal(1, CountOccurrences(extracted, Text));
    }

    [Fact]
    public void PdfUaRefusesGlyphsThatCannotMapToUnicode() {
        (int first, int second) = FindGlyphsOutsideCmap();
        var provider = new ClusterProvider(Text, new[] {
            Continuation(first),
            Continuation(second)
        });

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => CreateDocument(provider).ToBytes());

        Assert.Contains("glyph-unicode-mapping", exception.Message, StringComparison.Ordinal);
        Assert.Contains(first.ToString(CultureInfo.InvariantCulture), exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfUaRefusesUnmappedGlyphsInHeaderText() {
        (int first, int second) = FindGlyphsOutsideCmap();
        var provider = new ClusterProvider(Text, new[] {
            Continuation(first),
            Continuation(second)
        });
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family, LoadFont()))
            .SetTextShapingProvider(provider)
            .UsePdfUa(PdfComplianceProfile.PdfUa1, "en-US");
        PdfDocument document = PdfDocument.Create(options)
            .Header(header => header.FontFamily(Family).Text(Text))
            .Paragraph(paragraph => paragraph.AddText("Body").SetFontFamily(Family));
        document.Meta(title: "Shaped header");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => document.ToBytes());

        Assert.Contains("glyph-unicode-mapping", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PdfUaRefusesUnmappedGlyphsInStyledHeaderAndFooterRuns(bool header) {
        (int first, int second) = FindGlyphsOutsideCmap();
        var provider = new ClusterProvider(Text, new[] {
            Continuation(first),
            Continuation(second)
        });
        const string styledFamily = "Carlito Styled";
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family, LoadFont()))
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(styledFamily, LoadFont()))
            .SetTextShapingProvider(provider)
            .UsePdfUa(PdfComplianceProfile.PdfUa1, "en-US");
        // The running text font maps every glyph; only the styled run uses another face, with the unmapped glyphs.
        PdfDocument document = PdfDocument.Create(options);
        if (header) {
            document.Header(running => running.FontFamily(Family).Text(text => text.Text("Page ").Run(PdfTextRun.Normal(Text, fontFamily: styledFamily))));
        } else {
            document.Footer(running => running.FontFamily(Family).Text(text => text.Text("Page ").Run(PdfTextRun.Normal(Text, fontFamily: styledFamily))));
        }
        document.Paragraph(paragraph => paragraph.AddText("Body").SetFontFamily(Family));
        document.Meta(title: "Shaped running run");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => document.ToBytes());

        Assert.True(exception.Message.IndexOf("glyph-unicode-mapping", StringComparison.Ordinal) >= 0, exception.Message);
    }

    private static PdfDocument CreateDocument(IOfficeTextShapingProvider provider) {
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family, LoadFont()))
            .SetTextShapingProvider(provider)
            .UsePdfUa(PdfComplianceProfile.PdfUa1, "en-US");
        PdfDocument document = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText(Text).SetFontFamily(Family));
        document.Meta(title: "Shaped clusters");
        return document;
    }

    // Alternates and ligature parts that no character maps to, like a conjunct's half forms.
    private static (int First, int Second) FindGlyphsOutsideCmap() {
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(LoadFont(), Family);
        var mapped = new HashSet<int>(font.GetGlyphToUnicodeMappings().Select(static mapping => mapping.GlyphId));
        int[] unmapped = Enumerable.Range(1, font.GlyphCount - 1).Where(glyphId => !mapped.Contains(glyphId)).Take(2).ToArray();
        Assert.Equal(2, unmapped.Length);
        return (unmapped[0], unmapped[1]);
    }

    // Shaping adapters add a cluster's second and later glyphs without text, as HarfBuzz does for conjuncts.
    private static OfficeShapedGlyph Continuation(int glyphId) =>
        (OfficeShapedGlyph)typeof(OfficeShapedGlyph).GetMethod("CreatePositionedUnicodeContinuation",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!
            .Invoke(null, new object[] { glyphId, 0, 500, 0, 0, 0 })!;

    private static byte[] LoadFont() => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf"));

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0; index = text.IndexOf(value, index + value.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private sealed class ClusterProvider : IOfficeTextShapingProvider {
        private readonly string _text;
        private readonly IReadOnlyList<OfficeShapedGlyph> _glyphs;

        internal ClusterProvider(string text, IReadOnlyList<OfficeShapedGlyph> glyphs) {
            _text = text;
            _glyphs = glyphs;
        }

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) =>
            string.Equals(request.Text, _text, StringComparison.Ordinal) ? new OfficeTextShapingResult(_glyphs) : null;
    }
}
