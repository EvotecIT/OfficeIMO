using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfSymbolFontTests {
    // The advances are the standard fonts' own: alpha 631 and beta 549, check marks 755 and 846.
    [Theory]
    [InlineData("Symbol", "ab", "αβ", 11.80)]
    [InlineData("SymbolMT", "ab", "αβ", 11.80)]
    [InlineData("ZapfDingbats", "34", "✓✔", 16.01)]
    [InlineData("Wingdings-Regular", "Jl", "☺●", 10.00)]
    [InlineData("Webdings", "ac", "✔⬜", 10.00)]
    public void NonEmbeddedSymbolFontReadsAsItsCharacters(string font, string codes, string expected, double advance) {
        PdfReadPage page = Assert.Single(PdfReadDocument.Open(BuildPdf(font, codes)).Pages);
        IReadOnlyList<PdfTextSpan> spans = page.GetTextSpans();
        Assert.Equal(expected, spans[0].Text);
        PdfTextSpan next = Assert.Single(spans, span => span.Text.Contains("next", StringComparison.Ordinal));
        Assert.Equal(100D + advance, next.X, 1);
        Assert.Contains(expected, page.ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ToUnicodeMapOfASymbolFontTakesPrecedence() {
        const string Map = "1 begincodespacerange <00> <FF> endcodespacerange 2 beginbfchar <4A> <0058> <6C> <0059> endbfchar";

        PdfReadPage page = Assert.Single(PdfReadDocument.Open(BuildPdf("Wingdings-Regular", "Jl", Map)).Pages);

        Assert.Equal("XY", page.GetTextSpans()[0].Text);
    }

    [Fact]
    public void CompositeSymbolFontKeepsItsDeclaredCharacterMap() {
        var font = new PdfDictionary();
        font.Items["Type"] = new PdfName("Font");
        font.Items["Subtype"] = new PdfName("Type0");
        font.Items["BaseFont"] = new PdfName("ABCDEF+Wingdings-Regular");
        font.Items["Encoding"] = new PdfName("Identity-H");

        Assert.Equal("Identity-H", ResourceResolver.CreateFontResource("F1", font, new Dictionary<int, PdfIndirectObject>()).Encoding);
    }

    [Fact]
    public void SymbolFontIgnoresALatinBaseEncodingButKeepsItsDifferences() {
        var differences = new PdfArray();
        differences.Items.Add(new PdfNumber(65));
        differences.Items.Add(new PdfName("alpha"));
        var encoding = new PdfDictionary();
        encoding.Items["BaseEncoding"] = new PdfName("WinAnsiEncoding");
        encoding.Items["Differences"] = differences;
        var font = new PdfDictionary();
        font.Items["Type"] = new PdfName("Font");
        font.Items["Subtype"] = new PdfName("TrueType");
        font.Items["BaseFont"] = new PdfName("Wingdings-Regular");
        font.Items["Encoding"] = encoding;
        Func<byte, string> decode = ResourceResolver.CreateSimpleEncodingDecoder(
            ResourceResolver.CreateFontResource("F1", font, new Dictionary<int, PdfIndirectObject>()));

        Assert.Equal("\u2714", decode(0xFC));
        Assert.Equal("\u03B1", decode(65));
    }

    [Fact]
    public void WarningsGiveThePositionOfTheSymbolCode() {
        var options = new PdfCreateOptions { EmbedDefaultFonts = false };
        PdfTextRun run = new PdfTextRun("\uF021\uF021\uF0FC").SetFontFamily("Wingdings");

        Assert.Equal(new[] { 0, 1, 2 }, PdfTextDiagnostics.AnalyzeGeneratedTextRuns(new[] { run }, options, PdfStandardFont.Helvetica).Select(item => item.Index));
    }

    [Fact]
    public void SymbolFontCodeCanStandForACharacterOutsideTheBasicPlane() {
        var font = new PdfDictionary();
        font.Items["Type"] = new PdfName("Font");
        font.Items["Subtype"] = new PdfName("TrueType");
        font.Items["BaseFont"] = new PdfName("Wingdings-Regular");
        PdfFontResource resource = ResourceResolver.CreateFontResource("F1", font, new Dictionary<int, PdfIndirectObject>());

        Assert.Equal("\U0001F589", ResourceResolver.CreateSimpleEncodingDecoder(resource)(0x21));
    }

    [Fact]
    public void SymbolFontHasNoHyphenBehindTheHyphenCode() {
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(CreateSymbolFont());

        Assert.True(program.TryGetGlyphId('-', out _));
        Assert.False(program.TryGetGlyphId(0x2010, out _));
        Assert.False(program.TryGetGlyphId(0x2011, out _));
    }

    [Theory]
    [InlineData("Symbol", "ap", "απ")]
    [InlineData("Wingdings", "Jl", "☺●")]
    public void EmbeddedSymbolFontPaintsItsCodesAndKeepsTheirCharacters(string family, string codes, string expected) {
        byte[] symbolFont = CreateSymbolFont();
        string privateUse = string.Concat(codes.Select(code => (char)(0xF000 + code)));
        var options = new PdfCreateOptions { EmbedDefaultFonts = false };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, symbolFont));
        byte[] pdf = Create(options, family, codes, privateUse);

        // Both ways of storing the text select the same glyphs, which have one meaning.
        Assert.Equal(new[] { expected, expected }, ReadLines(pdf));
        using var independent = PdfPigDocument.Open(pdf);
        Assert.Equal(expected + expected, string.Concat(independent.GetPage(1).Letters.Select(letter => letter.Value)).Replace(" ", string.Empty));
        IReadOnlyList<PdfTextSpan> spans = PdfReadDocument.Open(pdf).Pages[0].GetTextSpans();
        Assert.All(spans, span => Assert.Contains(family, span.BaseFont!, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void TextInAMissingSymbolFontUsesTheCharactersItStandsFor() {
        var options = new PdfCreateOptions();
        options.FontFamily(new PdfEmbeddedFontFamily("Carlito", ReadCarlito()));

        Assert.Equal(new[] { "απ×", "α = αβ" }, ReadLines(Create(options, "Symbol", "ap\u00B4", "α\uF020= ab")));
    }

    [Fact]
    public void NonBreakingSpaceInASymbolFontIsNotWrittenAsItsSpace() {
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(CreateSymbolFont(), "Wingdings");
        Assert.True(program.TryGetGlyphId(0xA0, out int glyph));

        Assert.True(program.TextPinner.TryResolveCode(glyph, " ", out int space));
        bool hasOwnCode = program.TextPinner.TryResolveCode(glyph, "\u00A0", out int nonBreaking);

        // Without a code of its own it is written with ActualText.
        Assert.True(!hasOwnCode || nonBreaking != space);
    }

    [Fact]
    public void TextInAMissingSymbolFontStaysWhenNoFontHasItsCharacters() {
        var options = new PdfCreateOptions { EmbedDefaultFonts = false };

        Assert.Equal(new[] { "Jl", "123" }, ReadLines(Create(options, "Wingdings", "Jl", "123")));
    }

    private static byte[] Create(PdfCreateOptions options, string family, params string[] lines) {
        using PdfDocument document = PdfDocument.Create(options).Compose(composition => composition.Content(content => {
            foreach (string line in lines) {
                content.Paragraph(paragraph => {
                    paragraph.RunDefaults.FontFamily = family;
                    paragraph.AddText(line);
                });
            }
        }));
        return document.ToBytes();
    }

    private static string[] ReadLines(byte[] pdf) => PdfReadDocument.Open(pdf).ExtractText()
        .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).ToArray();

    // Carlito with the only character map Symbol and Wingdings have for Windows: (3,0), glyphs at U+F000 plus the code.
    private static byte[] CreateSymbolFont() {
        byte[] data = ReadCarlito();
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(data)!;
        var glyphs = new SortedDictionary<int, int>();
        for (char code = ' '; code <= '~'; code++) {
            Assert.True(font.TryGetGlyphMetrics(code, out int glyph, out _));
            glyphs[0xF000 + code] = glyph;
        }
        byte[] cmap = PdfTrueTypeUnicodeCmap.BuildUnicodeCmap(glyphs);
        cmap[7] = 0; // The encoding of the single Windows record: symbol instead of Unicode.
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        for (int record = 12; record < 12 + (data[4] << 8 | data[5]) * 16; record += 16) {
            int Read(int offset) => data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3];
            string tag = Encoding.ASCII.GetString(data, record, 4);
            tables[tag] = tag == "cmap" ? cmap : data.AsSpan(Read(record + 8), Read(record + 12)).ToArray();
        }
        return OfficeTrueTypeFont.WriteFontFile(tables);
    }

    private static byte[] ReadCarlito() => File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);

    private static byte[] BuildPdf(string font, string codes, string? toUnicode = null) {
        string content = $"BT /F1 10 Tf 100 100 Td ({codes}) Tj /F2 10 Tf (next) Tj ET";
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Contents 6 0 R /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> >>",
            $"<< /Type /Font /Subtype /Type1 /BaseFont /{font} {(toUnicode == null ? "" : "/ToUnicode 7 0 R ")}>>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            $"<< /Length {content.Length} >>\nstream\n{content}\nendstream"
        };
        if (toUnicode != null) objects.Add($"<< /Length {toUnicode.Length} >>\nstream\n{toUnicode}\nendstream");
        var pdf = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int start = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10")).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(start).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
