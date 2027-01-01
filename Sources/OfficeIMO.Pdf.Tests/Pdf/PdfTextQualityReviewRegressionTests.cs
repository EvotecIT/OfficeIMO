using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTextQualityReviewRegressionTests {
    [Theory]
    [InlineData("First FLAG fI", false)]
    [InlineData("office", true)]
    public void LigatureDiagnosticsUseTheSameCaseSensitiveInputsAsShaping(string text, bool expected) {
        byte[] font = File.ReadAllBytes(System.IO.Path.Combine(RepositoryTestPaths.Find(),
            "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf"));
        var diagnostics = PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, font, "paragraph", "Pinned");
        Assert.Equal(expected, diagnostics.Any(item => item.Code == "unsupported-font-ligature-substitution"));
    }

    [Theory]
    [InlineData("abc \u05D0\u05D1\u05D2", true)]
    [InlineData("abc\u05D0\u05D1\u05D2", true)]
    [InlineData("abc\u05D0\u05D1\u05D2123xyz", true)]
    [InlineData("\u05D0\u05D1\u05D2123", true)]
    [InlineData("\u05D0\u05D1\u05D2 123", true)]
    [InlineData("\u05D0\u05D1\u05D2", false)]
    public void ScalarBidiReorderingRetainsLogicalTextExceptForExactRtlReversal(string text, bool marked) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Select(character => (int)character).Distinct().ToArray());
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(data);
        PdfGlyphRun run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Bidi", PdfTextShapingMode.UnicodeScalar));
        Assert.Equal(marked ? text : null, run.ActualText);
        Assert.NotEqual(Enumerable.Range(0, text.Length), run.Glyphs.Select(glyph => glyph.TextIndex));
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { TextShapingMode = PdfTextShapingMode.UnicodeScalar }
                .FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(30))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(text, PdfReadDocument.Open(pdf).ExtractText().Trim());
        if (marked && text.IndexOf(' ') < 0) {
            if (text.EndsWith("xyz", StringComparison.Ordinal)) Assert.Contains("/ActualText", PdfTestContentText.ReadDecoded(pdf), StringComparison.Ordinal);
            else Assert.DoesNotContain("/ActualText", PdfTestContentText.ReadDecoded(pdf), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("ff", 0xFB00)]
    [InlineData("fi", 0xFB01)]
    [InlineData("fl", 0xFB02)]
    [InlineData("ffi", 0xFB03)]
    [InlineData("ffl", 0xFB04)]
    public void MixedScalarLatinLigatureRetainsItsSourceLetters(string letters, int ligature) {
        string text = letters + "\u05D0\u05D1\u05D2";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Select(character => (int)character).Concat(new[] { ligature }).Distinct().ToArray());
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(data);
        PdfGlyphRun run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Bidi", PdfTextShapingMode.LatinLigatures));
        Assert.Equal(letters, run.Glyphs[0].UnicodeText);
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { TextShapingMode = PdfTextShapingMode.LatinLigatures }
                .FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Canvas(canvas => canvas.Text(text, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(30))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(text, PdfReadDocument.Open(pdf).ExtractText().Trim());
    }

    [Theory]
    [InlineData("\u05D0\u05D1\u05D2 (Word) \u05D3\u05D4\u05D5 4.1", OfficeIMO.Drawing.OfficeTextDirection.RightToLeft)]
    [InlineData("Word \u05D0\u05D1\u05D2 text", OfficeIMO.Drawing.OfficeTextDirection.LeftToRight)]
    public void RightToLeftWordsReadAsPaintedWithoutReplacementText(string text, OfficeIMO.Drawing.OfficeTextDirection direction) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Select(character => (int)character).Distinct().ToArray());
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Paragraph(paragraph => {
                paragraph.BaseDirection = direction;
                paragraph.AddText(text);
            }).ToBytes();

        Assert.Equal(text, PdfReadDocument.Open(pdf).ExtractText().Trim());
        // Other readers turn the letters of a right-to-left replacement text around once more.
        Assert.DoesNotContain(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans(),
            static span => span.HasActualText && span.Text.IndexOf('\u05D1') >= 0);
    }

    [Theory]
    [InlineData("\u05D0\u05D1 (Hello World) \u05D2\u05D3", "(Hello World)")]
    [InlineData("\u05D0\u05D1 \"Word 4.1\" \u05D2\u05D3", "\"Word 4.1\"")]
    [InlineData("\u05D0\u05D1 4.1 Word \u05D2\u05D3", null)]
    [InlineData("\u05D0\u05D1 ((\u05D2\u05D3)) \u05D4\u05D5", null)]
    [InlineData("\u05D0) \u05D1\u05D2 (\u05D3\u05D4)", null)]
    public void MixedPhrasesInRightToLeftTextKeepTheirOrder(string text, string? paintedPhrase) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs((text + " ").Select(character => (int)character).Distinct().ToArray());
        PdfDocument Create() => PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data)));
        byte[][] files = {
            Create().Paragraph(paragraph => paragraph.AddText(text)).ToBytes(),
            Create().Canvas(canvas => canvas.Text(text, OfficeLength.Points(40), OfficeLength.Points(60), OfficeLength.Points(400), OfficeLength.Points(20))).ToBytes()
        };

        foreach (byte[] pdf in files) {
            PdfReadDocument document = PdfReadDocument.Open(pdf);
            Assert.Equal(text, document.ExtractText().Trim());
            if (paintedPhrase == null) continue;
            string painted = string.Concat(document.Pages[0].GetTextSpans().Where(static span => !span.HasActualText).OrderBy(static span => span.X).Select(static span => span.Text));
            Assert.Contains(paintedPhrase.Replace(" ", ""), painted.Replace(" ", ""));
        }
    }

    [Theory]
    [InlineData(OfficeAlignment.Start)]
    [InlineData(OfficeAlignment.Justify)]
    public void RightToLeftLinesWithPunctuationArePaintedFromTheLeft(OfficeAlignment alignment) {
        // Some readers drop the space between two words when the second one is painted to the left of the first.
        string text = string.Join(" ", Enumerable.Repeat("\u05D0\u05D1\u05D2 (\u05D3\u05D4), \u05D5\u05D6: \u05D7\u05D8.", 12));
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Distinct().Select(character => (int)character).ToArray());
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Paragraph(paragraph => paragraph.AddText(text), alignment).ToBytes();

        Assert.Equal(text, string.Join(" ", PdfReadDocument.Open(pdf).ExtractText().Split(new[] { ' ', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)));
        using var independent = UglyToad.PdfPig.PdfDocument.Open(pdf);
        var lines = independent.GetPage(1).Letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2)).ToArray();
        Assert.True(lines.Length > 1);
        Assert.All(lines, line => Assert.Equal(line.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.StartBaseLine.X), line.Select(letter => letter.StartBaseLine.X)));
    }

    [Theory]
    [InlineData("\u05D0\u05D1 \u05D2\u05D3", "\u05D0\u05D1\u05D2\u05D3", false, true)]
    [InlineData("\u05D0\u05D1,\u05D2\u05D3", "\u05D0\u05D1\u05D2\u05D3,", false, true)]
    [InlineData("\u05D0\u05D1, \u05D2\u05D3 (42)", "\u05D0\u05D1, \u05D2\u05D3 (42)", false, false)]
    [InlineData("\u05D0\u05D1 (Word 4.1) \u05D2\u05D3", "\u05D0\u05D1 (Word 4.1) \u05D2\u05D3", false, true)]
    // The caller chose where this text is extracted.
    [InlineData("\u05D0\u05D1", "\u05D0\u05D1", true, true)]
    public void RightToLeftReplacementTextIsLeftOutOnlyWhereThePaintReadsTheSame(string text, string painted, bool positioned, bool replaced) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs((painted + " ").Distinct().Select(character => (int)character).ToArray());
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Canvas(canvas => {
                if (positioned) canvas.ActualText(text, OfficeLength.Points(40), OfficeLength.Points(60), OfficeLength.Points(80), OfficeLength.Points(16), Paint);
                else canvas.ActualText(text, Paint);
            }).ToBytes();

        Assert.Equal(text, PdfReadDocument.Open(pdf).ExtractText().Trim());
        Assert.Equal(replaced, PdfReadDocument.Open(pdf).Pages[0].GetTextSpans().Any(static span => span.HasActualText));

        void Paint(PdfPageCanvas canvas) => canvas.Text(painted, OfficeLength.Points(40), OfficeLength.Points(60), OfficeLength.Points(200), OfficeLength.Points(20));
    }

    [Theory]
    [InlineData(0D, true)]
    [InlineData(4D, false)]
    public void RightToLeftPiecesNeedAReplacementTextWhereNoGapPartsTheirWords(double gap, bool replaced) {
        const string first = "\u05D0\u05D1", second = "\u05D2\u05D3";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs((first + second + " ").Select(character => (int)character).ToArray());
        PdfReadDocument Write(double x) => PdfReadDocument.Open(PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Canvas(canvas => canvas.ActualText(first + " " + second, line => {
                Paint(line, second, 40D);
                Paint(line, first, x);
            })).ToBytes());
        double end = Write(300D).Pages[0].GetGlyphTextSpans(includeHiddenOptionalContent: false, ignoreActualText: true)
            .Where(static span => span.X < 200D).Max(static span => span.X + span.LogicalLayoutAdvance);

        PdfReadDocument document = Write(end + gap);

        Assert.Equal(first + " " + second, document.ExtractText().Trim());
        Assert.Equal(replaced, document.Pages[0].GetTextSpans().Any(static span => span.HasActualText));

        static void Paint(PdfPageCanvas canvas, string text, double x) => canvas.Text(text, OfficeLength.Points(x), OfficeLength.Points(60), OfficeLength.Points(100), OfficeLength.Points(20));
    }

    [Fact]
    public void ADirectionStartsWithTheWholeClusterWhereTheOrderTurns() {
        // A Latin letter, then a pointed Hebrew letter painted after its mark, then the letter before it.
        PdfGlyphInfo[] glyphs = {
            new(1, "a", 0, 500), new(2, "\u05B8", 3, 0, 0, 0, 0, 0, logicalClusterStart: 2), new(3, "\u05D1", 2, 500), new(4, "\u05D0", 1, 500)
        };

        Assert.Equal(1, PdfGlyphClusters.EndOfDirection(glyphs, 0));
        Assert.Equal(glyphs.Length, PdfGlyphClusters.EndOfDirection(glyphs, 1));
    }

    [Theory]
    // The phrase can go on with "f(x)" on the next line.
    [InlineData("\u05D0\u05D1 (Word) f(", "\u05D0\u05D1 (Word) f(")]
    [InlineData("word( \u05D0\u05D1", "word) \u05D0\u05D1")]
    [InlineData("\u05D0\u05D1(", "\u05D0\u05D1)")]
    [InlineData("\u05D0 ))\u05D1((", "\u05D0 ((\u05D1))")]
    [InlineData("\u05D0 )\u05D1(\u05D2)\u05D3(", "\u05D0 (\u05D1)\u05D2(\u05D3)")]
    [InlineData("\u05D0) \u05D1 (\u05D2) \u05D3", "\u05D0) \u05D1 (\u05D2) \u05D3")]
    public void OnlyBracketsThatNameTheirPaintedShapeAreMirrored(string painted, string expected) =>
        Assert.Equal(expected, PdfTextDirectionAnalysis.RestoreBrackets(painted));

    [Fact]
    public void PaintedBracketsAreMirroredBesideAReplacementTextWithBrackets() {
        var line = new StringBuilder();
        List<(int Start, int End)>? replaced = null;
        PdfTextDirectionAnalysis.AppendLineText(line, "\u05D0) \u05D1 (\u05D2", replaced: true, ref replaced);
        PdfTextDirectionAnalysis.AppendLineText(line, " )\u05D3(", replaced: false, ref replaced);

        Assert.Equal("\u05D0) \u05D1 (\u05D2 (\u05D3)", PdfTextDirectionAnalysis.RestoreBrackets(line.ToString(), replaced));
    }

    [Fact]
    public void RightToLeftLettersPlacedOneByOneKeepOneFontSize() {
        const string letters = "\u05D0\u05D1";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(letters.Select(character => (int)character).ToArray());
        var options = new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Bidi", data));
        double width = PdfWriter.MeasurePositionedText(new PdfTextRun("\u05D0", fontSize: OfficeLength.Points(16)), options)!.Value;
        byte[] pdf = PdfDocument.Create(options).Canvas(canvas => {
            for (int index = 0; index < letters.Length; index++) {
                canvas.PositionedText(new[] { new PdfTextRun(letters.Substring(index, 1), fontSize: OfficeLength.Points(16)) },
                    PdfCanvasTextStructureRole.Span, 100D - index * width, 40D, width, 20D, fontSize: 16D, advanceWidth: width * 0.99999D);
            }
        }).ToBytes();

        // A reader takes a letter scaled by a rounding difference for another font size, and splits the word there.
        Assert.DoesNotContain("0.99999 0 0 1", PdfTestContentText.ReadDecoded(pdf), StringComparison.Ordinal);
        Assert.Equal(letters, PdfReadDocument.Open(pdf).ExtractText().Trim());
    }

    [Theory]
    [InlineData("ActualText", false)]
    [InlineData("ActualText", true)]
    [InlineData("Alt", false)]
    [InlineData("E", false)]
    public void RedactingAWordOfATaggedRightToLeftLineRemovesItsTextFromTheStructureTree(string key, bool search) {
        const string kept = "\u05D0\u05D1", removed = "\u05D2\u05D3", text = kept + " " + removed;
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Select(character => (int)character).ToArray());
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers }
                .FontFamily(new PdfEmbeddedFontFamily("Bidi", data)))
            .Canvas(canvas => canvas.ActualText(text, line => line.Text(text, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(30))))
            .ToBytes();
        // The replacement keeps the length, so the cross-reference table stays right.
        pdf = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(pdf).Replace("/ActualText ", ("/" + key).PadRight("/ActualText ".Length)));
        string stored = string.Concat(Encoding.BigEndianUnicode.GetBytes(removed).Select(value => value.ToString("X2")));
        Assert.Contains(stored, PdfTestContentText.ReadDecoded(pdf), StringComparison.OrdinalIgnoreCase);
        PdfTextSpan[] word = PdfReadDocument.Open(pdf).Pages[0].GetGlyphTextSpans(includeHiddenOptionalContent: false, ignoreActualText: true)
            .Where(static span => span.Text.Length > 0 && removed.IndexOf(span.Text[0]) >= 0).ToArray();
        double left = word.Min(static span => span.X), right = word.Max(static span => span.X + span.LogicalLayoutAdvance);

        byte[] redacted = search
            ? PdfRedactionApplier.Apply(pdf, PdfRedactionPlanner.Search(pdf, new PdfRedactionSearchOptions().AddLiteral(removed)))
            : PdfRedactionApplier.Apply(pdf, new[] { new PdfRedactionArea(1, left + 0.1D, word[0].Y, right - left - 0.2D, 5D) });

        Assert.DoesNotContain(stored, PdfTestContentText.ReadDecoded(redacted), StringComparison.OrdinalIgnoreCase);
        // A search removes the whole line by default.
        Assert.Equal(search ? string.Empty : kept, PdfReadDocument.Open(redacted).ExtractText().Trim());
    }

    [Fact]
    public void MixedSimpleAndCompositeJustificationDoesNotLeaveTwOnCompositeRuns() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', ' ');
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(160), global::OfficeIMO.OfficeLength.Points(200)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20), CompressContentStreams = false };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Embedded", data));
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddRuns(new[] {
            new PdfTextRun("A ", standardFont: PdfStandardFont.Helvetica),
            new PdfTextRun("A A A A A A A A A A A A A A A A", fontFamily: "Embedded")
        }), alignment: OfficeAlignment.Justify).ToBytes();
        string raw = Encoding.ASCII.GetString(pdf);
        Assert.Contains("/Subtype /Type0", raw, StringComparison.Ordinal);
        Assert.Contains("/Subtype /Type1", raw, StringComparison.Ordinal);
        Match[] spacing = Regex.Matches(raw, @"(-?\d+(?:\.\d+)?) Tw").Cast<Match>().ToArray();
        Assert.NotEmpty(spacing);
        Assert.All(spacing, match => Assert.Equal(0D, double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)));
        Assert.True(PdfReadDocument.Open(pdf).Pages[0].GetTextSpans().Select(span => span.Y).Distinct().Count() > 1);
    }
}
