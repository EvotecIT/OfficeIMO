using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfActualTextBaselineTests {
    [Fact]
    public void LigatureWithReplacementTextStaysInsideItsWord() {
        // A font can map one glyph to "fi" and write "ti" as a glyph whose replacement text is the two letters.
        const string cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange " +
            "1 beginbfrange <20> <7A> <0020> endbfrange 1 beginbfchar <01> <00660069> endbfchar endcmap end end";
        const string content = "BT /F1 10 Tf 1 0 0 1 20 100 Tm (con\\001den) Tj /Span << /ActualText (ti) >> BDC (n) Tj EMC (ality na) Tj /Span << /ActualText (ti) >> BDC (n) Tj EMC (on ) Tj (ends) Tj ET";
        string pdf = string.Join("\n", "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode 6 0 R >>", "endobj",
            "6 0 obj", "<< /Length " + cmap.Length + " >>", "stream", cmap, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF", "");

        PdfLogicalPage page = Assert.Single(PdfDocument.Load(System.Text.Encoding.ASCII.GetBytes(pdf)).Read().Pages);

        Assert.Equal(new[] { "confidentiality", "nation", "ends" }, page.Analysis.Lines.SelectMany(static line => line.Words).Select(static word => word.Text));
    }

    // Ruqaa styles join each letter above the next one and lean the alef of a lam-alef over the lam, which starts first.
    [Theory]
    [InlineData("1 0 0 1 20 100 Tm", 20)]
    [InlineData("1 0 0.3 1 20 100 Tm", 20)]
    [InlineData("0.01 0 0 0.01 20 100 Tm", 2000)]
    public void ArabicLettersThatStepAboveTheLineOrLeanOverEachOtherStayInTheirWord(string matrix, int size) {
        int unit = size / 20;
        byte[] bytes = CreateArabicPage("BT /F1 " + size + " Tf " + matrix + " [<01> 520 <02>] TJ <06> Tj <05> Tj " + unit + " Ts <03> Tj " +
            (6 * unit) + " Ts <04> Tj /Span << /ActualText <FEFF0645> >> BDC " + (13 * unit) + " Ts <03> Tj EMC ET");

        Assert.Equal("محمد لا", PdfReadDocument.Open(bytes).ExtractText().Trim());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal("محمد لا", loaded.Read().Text.Trim());
    }

    [Fact]
    public void SlantedWordWhoseLettersAreAllRaisedKeepsItsOrder() {
        byte[] bytes = CreateArabicPage("BT /F1 20 Tf 1 0 3 1 20 100 Tm 10 Ts <05> Tj 11 Ts <03> Tj ET");

        Assert.Equal("مد", PdfReadDocument.Open(bytes).ExtractText().Trim());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal("مد", loaded.Read().Text.Trim());
    }

    [Fact]
    public void NarrowAlefOverItsLamDoesNotSeparateTheLetterBeside() {
        byte[] bytes = CreateArabicPage("BT /F1 20 Tf 1 0 0 1 20 100 Tm <03> Tj [<01> 520 <02>] TJ <03> Tj ET");

        Assert.Equal("ملام", PdfReadDocument.Open(bytes).ExtractText().Trim());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal("ملام", loaded.Read().Text.Trim());
    }

    [Theory]
    // Letter by letter from the right, letter by letter from the left, and as one run.
    [InlineData("1 0 0 1 60 100 Tm <03> Tj 1 0 0 1 50 100 Tm <05> Tj 13 Ts 1 0 0 1 60 100 Tm <03> Tj 1 0 0 1 50 100 Tm <05> Tj", "\u0645\u062F")]
    [InlineData("1 0 0 1 50 100 Tm <05> Tj <03> Tj 13 Ts 1 0 0 1 50 100 Tm <05> Tj <03> Tj", "\u0645\u062F")]
    [InlineData("1 0 0 1 50 100 Tm <0503> Tj 13 Ts 1 0 0 1 50 100 Tm <0503> Tj", "\u0645\u062F")]
    // Only a lam-alef, whose letters overlap.
    [InlineData("1 0 0 1 50 100 Tm [<01> 520 <02>] TJ 13 Ts 1 0 0 1 50 100 Tm [<01> 520 <02>] TJ", "\u0644\u0627")]
    public void ArabicLineRaisedAsAWholeStaysApartFromTheSameTextBelow(string content, string letters) {
        byte[] bytes = CreateArabicPage("BT /F1 20 Tf " + content + " ET");
        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Equal(2, text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Length);
        Assert.All(letters, letter => Assert.Equal(2, text.Count(value => value == letter)));
        using var loaded = PdfDocument.Load(bytes);
        string logical = loaded.Read().Text;
        Assert.All(letters, letter => Assert.Equal(2, logical.Count(value => value == letter)));
    }

    private static byte[] CreateArabicPage(string content) {
        const string cmap = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange " +
            "6 beginbfchar <01> <0627> <02> <0644> <03> <0645> <04> <062D> <05> <062F> <06> <0020> endbfchar endcmap end end";
        string pdf = string.Join("\n", "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FirstChar 1 /LastChar 6 /Widths [500 800 500 500 500 250] /ToUnicode 6 0 R >>", "endobj",
            "6 0 obj", "<< /Length " + cmap.Length + " >>", "stream", cmap, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF", "");
        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    [Fact]
    public void DefaultMarkedArabicExtractsOneLogicalLineAndDescribesLettersWithTheirMarks() {
        const string source = "لَا لَأ السَّلَامُ";
        byte[] font = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
            "Website", "Apps", "OfficeIMO.Web.Converter", "Assets", "Fonts", "NotoSansArabic-Regular.ttf"));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360D), global::OfficeIMO.OfficeLength.Points(160D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(24D), Right = global::OfficeIMO.OfficeLength.Points(24D), Top = global::OfficeIMO.OfficeLength.Points(24D), Bottom = global::OfficeIMO.OfficeLength.Points(24D) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20D), Language = "ar"
        };
        options.EmbedStandardFont(PdfStandardFont.Helvetica, font, "Arabic baseline").ReportDiagnosticsTo(report);
        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText(source)).ToBytes();
        PdfReadDocument document = PdfReadDocument.Open(bytes);
        PdfReadPage page = Assert.Single(document.Pages);
        PdfTextSpan[] letters = page.GetTextSpans().Where(span => span.HasActualText).ToArray();

        // Each letter with marks, or joined lam-alef, has its own replacement, which starts at the letter.
        PdfTextSpan space = page.GetTextSpans().First(span => span.Text == " ");
        Assert.All(letters, letter => {
            Assert.InRange(letter.Text.Count(char.IsLetter), 1, 2);
            Assert.Equal(space.Y, letter.Y, 6);
        });
        Assert.Equal(source, document.ExtractText());
        using var loaded = PdfDocument.Load(bytes);
        Assert.Equal(source, loaded.Read().Text.Trim());
        Assert.Equal(source, page.ExtractTextWithColumns(new PdfTextLayoutOptions { ForceSingleColumn = true }));
        TextLayoutEngine.TextLine line = Assert.Single(TextLayoutEngine.BuildLines(page.GetTextSpans()));
        Assert.Equal(space.Y, line.Y, 6);
        report.ThrowIfLoss();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClosedMarkFirstReplacementUsesCompatibleBasePaintEvenUnderRotation(bool transformed) {
        string content = Replacement("6 Ts (m) Tj 0 Ts (a) Tj") + Tail;
        if (transformed) content = "q 0 2 -3 0 400 0 cm " + content + " Q";
        List<PdfTextSpan> spans = Parse(content);
        PdfTextSpan replacement = spans[0];

        TextLayoutEngine.TextLine line = Assert.Single(TextLayoutEngine.BuildLines(spans));

        Assert.Equal("a\u0301 tail", line.Text);
        Assert.Equal(0D, replacement.Advance);
        Assert.Equal(transformed ? 82D : 20D, replacement.X, 6);
        Assert.Equal(transformed ? 40D : 106D, replacement.Y, 6);
        Assert.Equal(transformed ? 100D : 20D, replacement.LogicalLayoutX, 6);
        Assert.Equal(transformed ? 40D : 100D, replacement.LogicalLayoutY, 6);
        // Editing's ordinary coordinate projection continues to see painted marks.
        Assert.Equal(transformed ? -82D : 106D,
            new PdfTextBaselineCoordinates(replacement.RotationDegrees).Normal(replacement), 6);
    }

    [Theory]
    [InlineData(6)]
    [InlineData(-3)]
    public void UniformRaisedReplacementKeepsItsAuthoredBaseline(int rise) {
        List<PdfTextSpan> spans = Parse(Replacement(rise + " Ts (m) Tj (a) Tj") + Tail);
        PdfTextSpan replacement = spans[0];

        Assert.Equal(100D + rise, replacement.Y, 6);
        Assert.Equal(replacement.Y, replacement.LogicalLayoutY, 6);
        Assert.Equal(2, TextLayoutEngine.BuildLines(spans).Count);
    }

    [Theory]
    [InlineData("multiline")]
    [InlineData("mixed-font")]
    [InlineData("mixed-transform")]
    [InlineData("mixed-clip")]
    [InlineData("backward")]
    [InlineData("nested")]
    [InlineData("unclosed")]
    [InlineData("no-base")]
    public void AmbiguousMarkFirstPaintKeepsItsConservativeOrigin(string kind) {
        string basePaint = kind switch {
            "multiline" => "0 Ts 1 0 0 1 20 80 Tm (a) Tj",
            "mixed-font" => "0 Ts /F2 10 Tf (a) Tj",
            "mixed-transform" => "0 Ts 2 0 0 1 20 100 Tm (a) Tj",
            "mixed-clip" => "0 Ts q 0 0 200 200 re W n (a) Tj Q",
            "backward" => "0 Ts (a) Tj 1 0 0 1 15 100 Tm (b) Tj",
            "nested" => "0 Ts /Span << /ActualText (a) >> BDC (a) Tj EMC",
            "no-base" => string.Empty,
            _ => "0 Ts (a) Tj"
        };
        string content = Replacement("6 Ts (m) Tj " + basePaint, closed: kind != "unclosed");
        List<PdfTextSpan> spans = Parse(content + (kind == "unclosed" ? string.Empty : Tail));
        PdfTextSpan replacement = spans[0];

        Assert.Equal(106D, replacement.Y, 6);
        Assert.Equal(replacement.X, replacement.LogicalLayoutX, 6);
        Assert.Equal(replacement.Y, replacement.LogicalLayoutY, 6);
        if (kind != "unclosed") Assert.Equal(2, TextLayoutEngine.BuildLines(spans).Count);
    }

    [Fact]
    public void MarkBeforeALetterWithoutAMappingTakesThePlaceOfTheLetter() {
        // Browsers leave shaped letters out of ToUnicode; the replacement text names them.
        PdfTextSpan replacement = Parse(Replacement("6 Ts (m) Tj 0 Ts (z) Tj") + Tail)[0];

        Assert.Equal(106D, replacement.Y, 6);
        Assert.Equal(100D, replacement.LogicalLayoutY, 6);
    }

    [Fact]
    public void LayoutAndIdentityClonesKeepTheBaselineSeparateFromPaintGeometry() {
        PdfTextSpan original = Parse(Replacement("6 Ts (m) Tj 0 Ts (a) Tj"))[0];
        foreach (PdfTextSpan clone in new[] {
            original.WithCanRestamp(false), original.WithVisualFontSize(12D), original.WithVisualText(original.Text)
        }) {
            Assert.Equal(106D, clone.Y, 6);
            Assert.Equal(100D, clone.LogicalLayoutY, 6);
        }
        PdfTextSpan translated = original.WithOffset(10D, 20D);
        Assert.Equal(126D, translated.Y, 6);
        Assert.Equal(120D, translated.LogicalLayoutY, 6);
        PdfTextSpan rotatedLayout = original.WithLayoutGeometry(50D, 60D, 90D, 200D);
        Assert.Equal(50D, rotatedLayout.X, 6);
        Assert.Equal(56D, rotatedLayout.LogicalLayoutX, 6);
        Assert.Equal(60D, rotatedLayout.LogicalLayoutY, 6);
    }

    // The parser boundary receives a zero-width mark, ordinary advancing glyphs, and an
    // intentionally unmapped code. ActualText owns logical Unicode independently of glyph codes.
    private static List<PdfTextSpan> Parse(string content) => TextContentParser.Parse(content,
        static (_, bytes) => string.Concat(bytes.Select(value => value == (byte)'m' ? "\u0301"
            : value == (byte)'z' ? string.Empty : ((char)value).ToString())),
        static (_, bytes) => bytes.Sum(value => value == (byte)'m' ? 0D : 500D), pageHeight: 200D);

    private static string Replacement(string paint, bool closed = true) =>
        "BT /F1 10 Tf 1 0 0 1 20 100 Tm /Span << /ActualText <FEFF00610301> >> BDC " +
        paint + (closed ? " EMC" : string.Empty) + " ET ";

    private const string Tail = "BT /F1 10 Tf 0 Ts 1 0 0 1 35 100 Tm (tail) Tj ET";
}
