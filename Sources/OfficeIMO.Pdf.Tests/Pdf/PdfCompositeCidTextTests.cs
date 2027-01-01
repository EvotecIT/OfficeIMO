using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// Composite fonts whose ToUnicode map is absent or incomplete: the CID's text comes from the Adobe character
/// collection and then from the embedded font program, as PDF viewers read it.
/// </summary>
public sealed class PdfCompositeCidTextTests {
    // Adobe-Japan1 CIDs 1-95 are the printable ASCII characters, so CID = character - 0x1F.
    private const string HelloJapan1Cids = "00290046004D004D0050";

    [Theory]
    [InlineData("Identity-H")]
    [InlineData("Identity-V")]
    public void IdentityCodesWithoutToUnicodeReadThroughTheAdobeCollection(string encoding) {
        byte[] pdf = BuildCompositePdf(encoding, "Japan1", HelloJapan1Cids);

        Assert.Contains("Hello", PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());
        Assert.Equal(PdfTextDecodingSource.PredefinedCMap, span.DecodingEvidence.Source);
        Assert.False(span.DecodingEvidence.UsedFallback);
        PdfDocumentReadResult read = PdfDocument.Load(pdf).Read();
        Assert.Contains("Hello", read.Text, StringComparison.Ordinal);
        Assert.Empty(read.TextDecodingDiagnostics);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void IdentityCodesWithoutToUnicodeReadThroughTheEmbeddedTrueTypeCmap(bool cidToGlyphStream) {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(font);
        const string expected = "Zürich Text";
        int[] glyphs = expected.Select(character => {
            Assert.True(program.TryGetGlyphId(character, out int glyph));
            return glyph;
        }).ToArray();
        // With a CIDToGIDMap stream the codes are CIDs 1..n; with Identity they are the glyph indices themselves.
        string codes = string.Concat((cidToGlyphStream ? Enumerable.Range(1, glyphs.Length) : glyphs)
            .Select(static code => code.ToString("X4", CultureInfo.InvariantCulture)));
        byte[]? map = null;
        if (cidToGlyphStream) {
            map = new byte[(glyphs.Length + 1) * 2];
            for (int cid = 1; cid <= glyphs.Length; cid++) {
                map[2 * cid] = (byte)(glyphs[cid - 1] >> 8);
                map[2 * cid + 1] = (byte)glyphs[cid - 1];
            }
        }

        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", codes, descendantSubtype: "CIDFontType2", fontProgram: font, cidToGlyphMap: map);

        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());
        Assert.Equal(expected, span.Text);
        Assert.Equal(PdfTextDecodingSource.FontProgram, span.DecodingEvidence.Source);
        Assert.False(span.DecodingEvidence.UsedFallback);
        Assert.Contains(expected, PdfDocument.Load(pdf).Read().Text, StringComparison.Ordinal);
    }

    // The CMap turns the code into CID 1086 of the embedded program although nothing gives the code a Unicode value.
    [Theory]
    [InlineData("UniKS-UCS2-H", false, "AC00")]
    [InlineData("/Identity-H usecmap 1 begincidchar <0003> 1086 endcidchar", true, "0003")]
    public void EmbeddedGlyphsAreDrawnThroughTheirCidWithoutAUnicodeMapping(string encoding, bool embeddedEncoding, string code) {
        const int cid = 1086;
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        Assert.True(PdfTrueTypeFontProgram.Parse(font).TryGetGlyphId('A', out int glyph));
        var map = new byte[(cid + 1) * 2];
        map[2 * cid] = (byte)(glyph >> 8);
        map[2 * cid + 1] = (byte)glyph;
        byte[] Build(string name, bool embedded, string codes) => BuildCompositePdf(name, "Unlisted", codes, descendantSubtype: "CIDFontType2",
            fontProgram: font, cidToGlyphMap: map, embeddedEncoding: embedded);

        Assert.Equal(RenderPng(Build("Identity-H", false, "043E")), RenderPng(Build(encoding, embeddedEncoding, code)));
        Assert.NotEqual(RenderPng(Build("Identity-H", false, "0000")), RenderPng(Build(encoding, embeddedEncoding, code)));
    }

    [Theory]
    [InlineData("UniKS-UCS2-H", "AC00")]
    [InlineData("90ms-RKSJ-H", "41")]
    public void AGlyphThatNothingDescribesIsLeftOutAndReportedInsteadOfStoppingThePage(string encoding, string code) {
        byte[] pdf = BuildCompositePdf(encoding, "Unlisted", code, followingText: "After");

        PdfPageRenderResult result = Render(pdf);
        Assert.Contains(result.CapabilityDiagnostics, static diagnostic => diagnostic.Code == "render.text.glyph-unresolved");
        Assert.Equal(RenderPng(BuildCompositePdf(encoding, "Unlisted", "", followingText: "After")), result.Bytes);
        Assert.NotEqual(RenderPng(BuildCompositePdf(encoding, "Unlisted", code)), result.Bytes);
        Assert.Throws<PdfUnsupportedTextMappingException>(() => PdfDocument.Load(pdf).Read());
    }

    // Text that ToUnicode covers never needs the embedded program, which is decoded only when something reads it.
    // The span still names the program's drawing family, also once its document is gone, and a code the map omits
    // still reads through the program.
    [Fact]
    public void EmbeddedTrueTypeProgramIsReadWhenFirstNeeded() {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(font);
        const string expected = "Zürich";
        int[] glyphs = expected.Select(character => {
            Assert.True(program.TryGetGlyphId(character, out int glyph));
            return glyph;
        }).ToArray();
        string Code(int glyph) => glyph.ToString("X4", CultureInfo.InvariantCulture);
        string codes = string.Concat(glyphs.Select(Code));
        // ToUnicode maps every glyph but the last one.
        string toUnicode = (glyphs.Length - 1).ToString(CultureInfo.InvariantCulture) + " beginbfchar " +
            string.Concat(Enumerable.Range(0, glyphs.Length - 1).Select(index =>
                "<" + Code(glyphs[index]) + "> <" + ((int)expected[index]).ToString("X4", CultureInfo.InvariantCulture) + "> ")) +
            "endbfchar";
        string mapped = codes.Substring(0, codes.Length - 4);

        byte[] covered = BuildCompositePdf("Identity-H", "Identity", mapped, toUnicode: toUnicode,
            descendantSubtype: "CIDFontType2", fontProgram: font);
        PdfTextSpan coveredSpan = ReadSingleSpan(covered);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        Assert.Equal(expected.Substring(0, expected.Length - 1), coveredSpan.Text);
        Assert.Equal(PdfTextDecodingSource.ToUnicode, coveredSpan.DecodingEvidence.Source);
        Assert.StartsWith("TestCid-", coveredSpan.DrawingFontFamily, StringComparison.Ordinal);

        byte[] partial = BuildCompositePdf("Identity-H", "Identity", codes, toUnicode: toUnicode,
            descendantSubtype: "CIDFontType2", fontProgram: font);
        PdfTextSpan partialSpan = Assert.Single(PdfReadDocument.Open(partial).Pages[0].GetTextSpans());
        Assert.Equal(expected, partialSpan.Text);
        Assert.Equal(0, partialSpan.DecodingEvidence.UnmappedCodeBytes);
        Assert.StartsWith("TestCid-", partialSpan.DrawingFontFamily, StringComparison.Ordinal);
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static PdfTextSpan ReadSingleSpan(byte[] pdf) => Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());

    // Identity codes are Japan1 CIDs (H, B, C, D); UniJIS-UCS2-H codes are UTF-16. ToUnicode maps only the first code.
    [Theory]
    [InlineData("Identity-H", "0029002300240025")]
    [InlineData("UniJIS-UCS2-H", "0041004200430044")]
    public void ToUnicodeKeepsPrecedenceAndTheCollectionSuppliesCodesItOmits(string encoding, string codes) {
        string firstCode = codes.Substring(0, 4);
        string toUnicode = "1 beginbfchar <" + firstCode + "> <0058> endbfchar";
        byte[] pdf = BuildCompositePdf(encoding, "Japan1", codes, toUnicode: toUnicode);

        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());
        Assert.Equal("XBCD", span.Text);
        Assert.Equal(PdfTextDecodingSource.ToUnicode, span.DecodingEvidence.Source);
        Assert.Equal(0, span.DecodingEvidence.UnmappedCodeBytes);
        Assert.Equal("XBCD", PdfDocument.Load(pdf).Read().Text.Trim());

        // A code neither ToUnicode nor the collection maps stays unmapped: a named CMap refuses the run, and an
        // Identity run reports the code's bytes as unmapped. Lenient plain extraction leaves the refused run out and
        // keeps the rest of the page; strict parsing fails.
        byte[] unmapped = BuildCompositePdf(encoding, "Japan1", firstCode + "FFFF", toUnicode: toUnicode, followingText: "Readable");
        if (encoding == "UniJIS-UCS2-H") {
            Assert.Equal("Readable", PdfReadDocument.Open(unmapped).ExtractText().Trim());
            Assert.Throws<PdfUnsupportedTextMappingException>(() =>
                PdfReadDocument.Open(unmapped, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }).ExtractText());
        } else {
            PdfTextSpan partial = PdfReadDocument.Open(unmapped).Pages[0].GetTextSpans()[0];
            Assert.Equal(2, partial.DecodingEvidence.UnmappedCodeBytes);
            Assert.True(partial.DecodingEvidence.UsedFallback);
        }
    }

    [Fact]
    public void IdentityToUnicodeNameReadsEachCodeAsUtf16() {
        string codes = string.Concat("Grüße".Select(static character => ((int)character).ToString("X4", CultureInfo.InvariantCulture)));
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", codes, toUnicodeName: "Identity-H");

        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());

        Assert.Equal("Grüße", span.Text);
        Assert.Equal(PdfTextDecodingSource.ToUnicode, span.DecodingEvidence.Source);
        Assert.Equal("Grüße", PdfDocument.Load(pdf).Read().Text.Trim());
    }

    [Fact]
    public void RepeatedIdentityCodeKeepsItsOwnSpacingAndFontSize() {
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", "0041", toUnicodeName: "Identity-H",
            textOperators: "<0041> Tj <0041> Tj 2 Tc <0041> Tj <0041> Tj 0 Tc /F1 9 Tf <0041> Tj <0041> Tj");
        using PdfDocument document = PdfDocument.Load(pdf);
        IReadOnlyList<PdfTextSpan> spans = Assert.Single(document.Read().Pages).Analysis.DecodedRuns;
        var expected = new (double X, double Advance, double PaintedAdvance)[] {
            (72D, 18D, 18D), (90D, 18D, 18D),
            (108D, 20D, 18D), (128D, 20D, 18D),
            (148D, 9D, 9D), (157D, 9D, 9D)
        };

        Assert.Equal(expected.Length, spans.Count);
        for (int index = 0; index < spans.Count; index++) {
            Assert.True(spans[index].TryGetGlyphs(out IReadOnlyList<PdfTextGlyph> glyphs));
            PdfTextGlyph glyph = Assert.Single(glyphs);
            Assert.Equal("A", glyph.Text);
            Assert.Equal(new byte[] { 0, 0x41 }, glyph.EncodedBytes);
            Assert.Equal(expected[index].X, glyph.X, 6);
            Assert.Equal(expected[index].Advance, glyph.Advance, 6);
            Assert.Equal(expected[index].PaintedAdvance, glyph.PaintedAdvance, 6);
        }
    }

    // UTF-8 style codespaces mix one- to four-byte codes. The embedded CMap splits the text even when its collection has
    // no bundled Unicode map, so ToUnicode can map each code.
    [Fact]
    public void EmbeddedMixedLengthEncodingCMapSplitsCodesForToUnicode() {
        const string encodingCMap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n" +
            "/CIDSystemInfo << /Registry (Adobe) /Ordering (Custom) /Supplement 0 >> def /CMapName /Custom-UTF8 def /CMapType 1 def\n" +
            "4 begincodespacerange\n<00> <7F>\n<C080> <DFBF>\n<E08080> <EFBFBF>\n<F0808080> <F7BFBFBF>\nendcodespacerange\n" +
            "4 begincidchar\n<61> 1\n<62> 2\n<e38081> 3\n<f0a8a780> 4\nendcidchar\nendcmap CMapName currentdict /CMap defineresource pop end end";
        const string toUnicode = "4 beginbfchar\n<61> <0061>\n<62> <0062>\n<e38081> <3001>\n<f0a8a780> <D862DDC0>\nendbfchar";

        byte[] pdf = BuildCompositePdf(encodingCMap, "Custom", "61E3808162F0A8A780", toUnicode: toUnicode, embeddedEncoding: true);

        Assert.Equal("a、b\U000289C0", PdfReadDocument.Open(pdf).Pages[0].ExtractText().Trim());
        Assert.Equal("a、b\U000289C0", PdfDocument.Load(pdf).Read().Text.Trim());
    }

    private const string OneByteCodesAsCids = "/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> def\n" +
        "1 begincodespacerange\n<00> <FF>\nendcodespacerange\n1 begincidrange\n<00> <FF> 0\nendcidrange";

    // Some producers rewrite a simple font as a composite one that keeps its one-byte codes and names no text for them.
    [Theory]
    [InlineData("/TestCid", true, true)]
    [InlineData("/TestCid", false, false)]
    // The codes of a symbol font are no letters.
    [InlineData("/Symbol1", true, false)]
    public void OneByteCodesOfARewrittenSimpleFontReadAsWinAnsi(string fontName, bool useWinAnsiFallback, bool readable) {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        byte[] pdf = BuildCompositePdf(OneByteCodesAsCids, "Identity", "546F74616C3A2037", embeddedEncoding: true,
            descendantSubtype: "CIDFontType2", fontProgram: font, cidToGlyphMap: new byte[512]);
        Encoding bytes = Encoding.GetEncoding("ISO-8859-1");
        pdf = bytes.GetBytes(bytes.GetString(pdf).Replace("/TestCid", fontName));
        using PdfDocument document = PdfDocument.Load(pdf, new PdfLoadOptions { UseWinAnsiFallback = useWinAnsiFallback });

        if (readable) Assert.Equal("Total: 7", document.Read().Text.Trim());
        else Assert.Throws<PdfUnsupportedTextMappingException>(() => document.Read());
    }

    // Comments and strings in a character map hold no mappings, whatever they look like. A string can hold parentheses and a percent sign.
    [Theory]
    [InlineData("3 beginbfchar % endbfchar\n<0041> % <0058>\n<0061>\n% <0042> <0058>\n<0042> <0062> <0043> <0063> endbfchar")]
    [InlineData("3 beginbfchar <0041> <0061> <0042> <0062> <0043> <0063> endbfchar /Note (100% \\) (1 beginbfrange <0041> <0043> <0058> endbfrange)) def")]
    [InlineData("1 beginbfrange <0041> <0043> [<0061> % <0058> ]\r<0062> <0063>] endbfrange % 1 beginbfchar <0041> <0058> endbfchar")]
    public void CommentsAndStringsOfAToUnicodeMapAreNoMappings(string toUnicode) {
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", "004100420043", toUnicode: toUnicode);

        Assert.Equal("abc", PdfDocument.Load(pdf).Read().Text.Trim());
    }

    // Scanning software maps every code of an invisible text layer with one range. Codes with a mapping of their own keep it.
    [Theory]
    [InlineData("1 beginbfrange <0000> <FFFF> <0000> endbfrange", "abc")]
    [InlineData("1 beginbfchar <0061> <0058> endbfchar 1 beginbfrange <0000> <FFFF> <0000> endbfrange 1 beginbfrange <0062> <0062> <0059> endbfrange", "XYc")]
    public void OneRangeCanMapEveryTwoByteCode(string toUnicode, string expected) {
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", "006100620063", toUnicode: toUnicode);

        PdfDocumentReadResult read = PdfDocument.Load(pdf).Read();

        Assert.Equal(expected, read.Text.Trim());
        Assert.Empty(read.TextDecodingDiagnostics);
    }

    [Theory]
    [InlineData("1 beginbfrange <0000> <FFFF> <0000> endbfrange", false)]
    [InlineData("1 beginbfrange <00000000> <FFFFFFFF> <0000> endbfrange", true)]
    public void MappingsLeftOutOfAToUnicodeMapAreReported(string range, bool reported) {
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", "0061", toUnicode: "1 beginbfchar <0061> <0061> endbfchar " + range);

        PdfFontInfo font = Assert.Single(PdfDocument.Load(pdf).Resources.Fonts().Fonts, static font => font.HasToUnicode);

        Assert.Equal(reported, font.Diagnostics.Any(static item => item.Code == PdfFontInspectionDiagnosticCode.IncompleteToUnicode));
    }

    [Fact]
    public void TabLeftOutOfAToUnicodeMapReadsAsASpace() {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        byte[] pdf = BuildCompositePdf(OneByteCodesAsCids, "Identity", "610962", toUnicode: "2 beginbfchar\n<61> <0061>\n<62> <0062>\nendbfchar", embeddedEncoding: true,
            descendantSubtype: "CIDFontType2", fontProgram: font, cidToGlyphMap: new byte[512]);

        Assert.Equal("a b", PdfDocument.Load(pdf).Read().Text.Trim());
    }

    [Fact]
    public void EmbeddedEncodingResolvesAShortOverrideOnlyAfterTheLongCodeFails() {
        const string encoding = "/CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 0 >> def\n" +
            "2 begincodespacerange\n<00> <7F>\n<E08080> <EFBFBF>\nendcodespacerange\n" +
            "3 begincidchar\n<E0> 34\n<E08080> 35\n<63> 68\nendcidchar";
        byte[] pdf = BuildCompositePdf(encoding, "Japan1", "E0E063E08080", embeddedEncoding: true);
        using var document = PdfDocument.Load(pdf);
        Assert.Equal("AAcB", document.ExtractText().Trim());
        Assert.Equal("AAcB", document.Read().Text.Trim());
    }

    // A simple font's ToUnicode map can cover only some codes; Differences name the rest, including accented
    // letters spelled as a base letter and an accent.
    [Fact]
    public void PartialSimpleToUnicodeReadsOmittedCodesThroughDifferences() {
        string content = "BT /F1 12 Tf 20 100 Td <0102030441> Tj ET";
        byte[] pdf = BuildPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding " +
                "/Differences [1 /ccaron /uring /Scommaaccent /tcommaaccent] >> /ToUnicode 6 0 R >>",
            Stream(content),
            Stream("1 beginbfchar <41> <0058> endbfchar"));

        PdfTextSpan span = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans());

        Assert.Equal("čůȘţX", span.Text);
        Assert.Equal(PdfTextDecodingSource.ToUnicode, span.DecodingEvidence.Source);
        Assert.False(span.DecodingEvidence.UsedFallback);
        Assert.Equal("čůȘţX", PdfDocument.Load(pdf, new PdfLoadOptions { UseWinAnsiFallback = false }).Read().Text.Trim());
    }

    [Fact]
    public void VerticalWritingStacksGlyphsCenteredOnTheTextPosition() {
        // ISO 32000-1, 9.7.4.3: DW2 defaults to [880 -1000], so each glyph hangs 0.88 em below the position,
        // centred on it, and the next one starts a full em lower.
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        Assert.True(PdfTrueTypeFontProgram.Parse(font).TryGetGlyphId('H', out int glyph));
        string code = glyph.ToString("X4", CultureInfo.InvariantCulture);
        byte[] pdf = BuildCompositePdf("Identity-V", "Identity", code + code, descendantSubtype: "CIDFontType2", fontProgram: font,
            textOperators: "5 0 0 5 300 600 Tm <" + code + code + "> Tj");

        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf), background: OfficeColor.White);
        int[] rows = Enumerable.Range(0, page.Height)
            .Where(y => Enumerable.Range(0, page.Width).Any(x => page.GetPixel(x, y).R < 128)).ToArray();
        int[] columns = Enumerable.Range(0, page.Width)
            .Where(x => Enumerable.Range(0, page.Height).Any(y => page.GetPixel(x, y).R < 128)).ToArray();
        int gap = Enumerable.Range(1, rows.Length - 1).Single(index => rows[index] != rows[index - 1] + 1);

        const double em = 90D;
        Assert.InRange(rows[gap] - rows[0], em - 2D, em + 2D);
        Assert.True(columns[0] < 300 && columns[columns.Length - 1] > 300);
    }

    [Fact]
    public void WordsWithoutKnownCharactersBecomePicturesOnASlide() {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "OfficeIMOBaselineSans-Regular.ttf"));
        PdfTrueTypeFontProgram program = PdfTrueTypeFontProgram.Parse(font);
        string Code(char letter) => program.TryGetGlyphId(letter, out int glyph) ? glyph.ToString("X4", CultureInfo.InvariantCulture) : throw new InvalidOperationException();
        string known = Code('A'), unknown = Code('H');
        // Without character maps the program doesn't name its glyphs either.
        int record = Enumerable.Range(0, font[5]).Select(static table => 12 + table * 16).Single(at => Encoding.ASCII.GetString(font, at, 4) == "cmap");
        int offset = font[record + 8] << 24 | font[record + 9] << 16 | font[record + 10] << 8 | font[record + 11];
        font[offset + 2] = font[offset + 3] = 0;
        string toUnicode = "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n1 beginbfchar\n<" + known + "> <0041>\nendbfchar\n";
        // The font tells one of two characters, none, and all.
        byte[] pdf = BuildCompositePdf("Identity-H", "Identity", string.Empty, toUnicode: toUnicode, descendantSubtype: "CIDFontType2", fontProgram: font,
            textOperators: "<" + known + unknown + "> Tj 0 -60 Td <" + unknown + unknown + "> Tj 0 -60 Td <" + known + "> Tj");

        using PowerPointDocument deck = PdfDocument.Load(pdf).ConvertToPowerPointWithEvidence(PdfPowerPointExportOptions.CreateEditableContent()).Value;

        PowerPointSlide slide = Assert.Single(deck.Slides);
        Assert.Equal("A", Assert.Single(slide.TextBoxes).Text);
        Assert.Equal(2, slide.Shapes.OfType<PowerPointImage>().Count());
    }

    private static byte[] RenderPng(byte[] pdf) => Render(pdf).Bytes!;

    private static PdfPageRenderResult Render(byte[] pdf) => Assert.Single(PdfDocument.Load(pdf).Render.Pages(new PdfImageExportOptions { Scale = 1D }));

    private static byte[] BuildCompositePdf(string encoding, string ordering, string codes, string? toUnicode = null,
        string? toUnicodeName = null, string descendantSubtype = "CIDFontType0", byte[]? fontProgram = null,
        byte[]? cidToGlyphMap = null, bool embeddedEncoding = false, string? followingText = null,
        string? textOperators = null) {
        var objects = new List<object> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R " +
                "/F2 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /Contents 5 0 R >>",
            string.Empty, // 4: Type0 font
            Stream("BT /F1 18 Tf 72 700 Td " + (textOperators ?? "<" + codes + "> Tj") + " ET" +
                (followingText is null ? string.Empty : " BT /F2 12 Tf 72 650 Td (" + followingText + ") Tj ET")),
            string.Empty // 6: descendant
        };
        string fontEntries = string.Empty;
        if (embeddedEncoding) {
            objects.Add(Stream(encoding));
            fontEntries += " /Encoding " + objects.Count + " 0 R";
        } else {
            fontEntries += " /Encoding /" + encoding;
        }
        if (toUnicode != null) {
            objects.Add(Stream(toUnicode));
            fontEntries += " /ToUnicode " + objects.Count + " 0 R";
        } else if (toUnicodeName != null) {
            fontEntries += " /ToUnicode /" + toUnicodeName;
        }
        string descendantEntries = string.Empty;
        if (fontProgram != null) {
            objects.Add((Dictionary: "<< /Length1 " + fontProgram.Length.ToString(CultureInfo.InvariantCulture) + " >>", Data: fontProgram));
            objects.Add("<< /Type /FontDescriptor /FontName /OfficeIMOBaselineSans /Flags 32 /FontBBox [0 -250 1000 900] /ItalicAngle 0 " +
                "/Ascent 900 /Descent -250 /CapHeight 700 /StemV 80 /FontFile2 " + (objects.Count) + " 0 R >>");
            descendantEntries += " /FontDescriptor " + objects.Count + " 0 R";
        }
        if (cidToGlyphMap != null) {
            objects.Add((Dictionary: "<< >>", Data: cidToGlyphMap));
            descendantEntries += " /CIDToGIDMap " + objects.Count + " 0 R";
        } else if (descendantSubtype == "CIDFontType2") {
            descendantEntries += " /CIDToGIDMap /Identity";
        }
        objects[3] = "<< /Type /Font /Subtype /Type0 /BaseFont /TestCid" + fontEntries + " /DescendantFonts [6 0 R] >>";
        objects[5] = "<< /Type /Font /Subtype /" + descendantSubtype + " /BaseFont /TestCid /CIDSystemInfo << /Registry (Adobe) /Ordering (" +
            ordering + ") /Supplement 0 >> /DW 1000" + descendantEntries + " >>";
        return BuildPdf(objects.ToArray());
    }

    private static string Stream(string content) =>
        "<< /Length " + Encoding.ASCII.GetByteCount(content).ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" + content + "\nendstream";

    // Objects are either complete object text or a stream's dictionary and binary data.
    private static byte[] BuildPdf(params object[] objects) {
        using var pdf = new MemoryStream();
        void Write(string text) {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            pdf.Write(bytes, 0, bytes.Length);
        }
        Write("%PDF-1.7\n");
        var offsets = new List<long>();
        for (int index = 0; index < objects.Length; index++) {
            offsets.Add(pdf.Position);
            Write((index + 1).ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
            if (objects[index] is ValueTuple<string, byte[]> stream) {
                string dictionary = stream.Item1.Substring(0, stream.Item1.Length - 2) +
                    "/Length " + stream.Item2.Length.ToString(CultureInfo.InvariantCulture) + " >>";
                Write(dictionary + "\nstream\n");
                pdf.Write(stream.Item2, 0, stream.Item2.Length);
                Write("\nendstream");
            } else {
                Write((string)objects[index]);
            }
            Write("\nendobj\n");
        }
        long xref = pdf.Position;
        Write("xref\n0 " + (objects.Length + 1).ToString(CultureInfo.InvariantCulture) + "\n0000000000 65535 f \n");
        foreach (long offset in offsets) Write(offset.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
        Write("trailer\n<< /Size " + (objects.Length + 1).ToString(CultureInfo.InvariantCulture) + " /Root 1 0 R >>\nstartxref\n" +
            xref.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");
        return pdf.ToArray();
    }
}
