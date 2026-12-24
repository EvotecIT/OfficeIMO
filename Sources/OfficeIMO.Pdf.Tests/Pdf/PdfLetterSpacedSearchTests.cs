using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfLetterSpacedSearchTests {
    private const string WrittenSpaces = "BT /F1 12 Tf 72 700 Td (S E C R E T) Tj ET\n";
    // The clip ends inside the last letter.
    private const string Clipped = "q 60 680 74 40 re W n " + WrittenSpaces + "Q\n";
    private const string SpacedIdentifier = "BT /F1 12 Tf 72 700 Td (PESEL: 4 4 0 5 1 4 0 1 3 5 9) Tj ET\n";
    private const string PlacedByAdjustment = "BT /F1 12 Tf 72 700 Td [(S) -450 (E) -450 (C) -450 (R) -450 (E) -450 (T)] TJ ET\n";
    private const string PublicLine = "BT /F1 12 Tf 72 600 Td (Public summary) Tj ET\n";

    // Helvetica advances, so letters can be placed with an even gap as well as at an even pitch.
    private static readonly Dictionary<char, int> Widths = new() {
        ['S'] = 667, ['E'] = 667, ['C'] = 722, ['R'] = 722, ['T'] = 611, ['O'] = 778, ['P'] = 667, ['I'] = 278, ['W'] = 944, [' '] = 278
    };

    public static TheoryData<string, string> SpacedWords => new() {
        { WrittenSpaces, "SECRET" },
        { PlacedByAdjustment, "SECRET" },
        { PlaceLetters("SECRET", 72, 700, 2.5), "SECRET" },
        { PlaceLetters("SECRET", 72, 700, 9), "SECRET" },
        { PlaceAtPitch("TWISTER", 72, 700, 14.2), "TWISTER" },
        { PlaceLetters("SECRET", 72, 700, 4) + PlaceLetters("SECTOR", 72, 684, 4), "SECRET" },
        { "BT /F1 12 Tf 72 700 Td (Mark the S E C R E T, file) Tj ET\n", "secret" },
        { "BT /F1 12 Tf 72 700 Td (T O P   S E C R E T) Tj ET\n", "TOP SECRET" },
        { PlaceLetters("TOP SECRET", 72, 700, 4), "top secret" },
        { PlaceLetters("TOP SECRET", 72, 700, 4), "SECRET" },
        { "BT /F1 12 Tf 72 700 Td (Pages 1 2 3 4) Tj ET\n", "Pages 1234" },
        { "BT /F1 12 Tf 0 1 -1 0 300 200 Tm (S E C R E T) Tj ET\n", "SECRET" }
    };

    [Theory]
    [MemberData(nameof(SpacedWords))]
    public void SearchFindsLetterSpacedWords(string content, string query) {
        PdfDocument document = PdfDocument.Load(BuildPdf(content + PublicLine));

        PdfTextMatch match = Assert.Single(document.TextEditor.Find(query, new PdfTextSearchOptions { WholeWords = true }));

        Assert.Equal(query, match.Text, ignoreCase: true);
        Assert.Single(match.VisualLineBounds);
    }

    [Fact]
    public void SpacedMatchCoversTheWholeWordAndCanBeReplaced() {
        PdfDocument document = PdfDocument.Load(BuildPdf(PlaceLetters("SECRET", 72, 700, 4) + PublicLine));
        PdfTextMatch match = Assert.Single(document.TextEditor.Find("SECRET"));

        // Six letters and five gaps of 4 points.
        Assert.Equal(72D, match.X, 1);
        Assert.Equal((667 + 667 + 722 + 722 + 667 + 611) * 0.012 + 20, match.Width, 1);
        PdfDocument replaced = document.TextEditor.ReplaceAll("SECRET", "OPEN").Document;

        Assert.Empty(replaced.TextEditor.Find("SECRET"));
        Assert.Single(replaced.TextEditor.Find("OPEN"));
        Assert.Single(replaced.TextEditor.Find("Public summary"));
    }

    [Theory]
    // Single letters in a sentence.
    [InlineData("BT /F1 12 Tf 72 700 Td (Let x y z be points) Tj ET\n", "xyz")]
    // Part of a row of separate numbers, such as page links.
    [InlineData("BT /F1 12 Tf 72 700 Td (1 2 3 4 5 6 7 8 9) Tj ET\n", "345")]
    // The same row with a navigation symbol, which leaves the digits a number of their own.
    [InlineData("BT /F1 12 Tf 72 700 Td (1 2 3 4 5 6 7 8 9 >) Tj ET\n", "345")]
    // A word before the numbers doesn't make part of the row a match.
    [InlineData("BT /F1 12 Tf 72 700 Td (Pages 1 2 3 4 5 6 7 8 9) Tj ET\n", "Pages 123")]
    // Two single letters.
    [InlineData("BT /F1 12 Tf 72 700 Td (Y N Y Y N) Tj ET\n", "NY")]
    // Letters far enough apart to be columns.
    [InlineData("BT /F1 12 Tf 72 700 Td (S) Tj 28 0 Td (E) Tj 28 0 Td (C) Tj ET\n", "SEC")]
    // Words keep their gap.
    [InlineData("BT /F1 12 Tf 72 700 Td (T O P   S E C R E T) Tj ET\n", "TOPSECRET")]
    public void SearchDoesNotJoinSeparateCharacters(string content, string query) {
        Assert.Empty(PdfDocument.Load(BuildPdf(content)).TextEditor.Find(query));
    }

    [Fact]
    public void SearchDoesNotJoinSingleLettersAcrossTableCells() {
        var content = new StringBuilder();
        for (int row = 0; row < 5; row++) {
            content.Append(FormattableString.Invariant($"BT /F1 10 Tf 72 {700 - row * 14} Td (Item number {row}) Tj ET\n"));
            for (int column = 0; column < 4; column++)
                content.Append(FormattableString.Invariant($"BT /F1 10 Tf {160 + column * 16} {700 - row * 14} Td ({"SECT"[column]}) Tj ET\n"));
        }

        Assert.Empty(PdfDocument.Load(BuildPdf(content.ToString())).TextEditor.Find("SECT"));
    }

    [Theory]
    [InlineData(WrittenSpaces, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(WrittenSpaces, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData(PlacedByAdjustment, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(PlacedByAdjustment, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData(null, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(null, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData(Clipped, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(Clipped, PdfRedactionTextSelection.MatchedGlyphs)]
    public void RedactionSearchRemovesLetterSpacedWords(string? content, PdfRedactionTextSelection selection) {
        PdfDocument document = PdfDocument.Load(BuildPdf((content ?? PlaceLetters("SECRET", 72, 700, 6)) + PublicLine));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions { TextSelection = selection }.AddLiteral("secret"));

        Assert.True(plan.IsReviewable, string.Join("; ", plan.Findings.Select(static finding => finding.Message)));
        Assert.Single(plan.Areas);
        PdfRedactionApplyResult result = document.Redactions.Apply(plan);
        Assert.True(result.Evidence.IsVerified, result.Evidence.Summary);
        Assert.Equal("Public summary", result.ToDocument().Read().Text.Trim());
    }

    [Theory]
    [InlineData(PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(PdfRedactionTextSelection.MatchedGlyphs)]
    public void RedactionCoversEveryLetterWhenEarlierTextShiftsTheWord(PdfRedactionTextSelection selection) {
        // The repeated spaces and narrow letters put the word further left than an even share of the run would.
        PdfDocument document = PdfDocument.Load(BuildPdf("BT /F1 12 Tf 72 700 Td (IIIIIIIIII   S E C R E T) Tj ET\n" + PublicLine));

        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions { TextSelection = selection }.AddLiteral("SECRET"));

        PdfRedactionArea area = Assert.Single(plan.Areas);
        double wordStart = 72 + (10 * 278 + 3 * 278) * 0.012;
        double wordEnd = wordStart + (667 + 667 + 722 + 722 + 667 + 611 + 5 * 278) * 0.012;
        Assert.InRange(area.X, wordStart - 1, wordStart + 0.01);
        Assert.InRange(area.X + area.Width, wordEnd - 0.01, wordEnd + 1);
        PdfRedactionApplyResult result = document.Redactions.Apply(plan);
        Assert.True(result.Evidence.IsVerified, result.Evidence.Summary);
        string text = result.ToDocument().Read().Text;
        Assert.Contains("IIIIIIIIII", text, StringComparison.Ordinal);
        Assert.DoesNotContain(text.Replace("Public summary", string.Empty), static character => "SECRT".IndexOf(character) >= 0);
    }

    [Theory]
    [InlineData(WrittenSpaces, "\\bSECRET\\b", null, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(WrittenSpaces, "\\bSECRET\\b", null, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData(Clipped, "\\bSECRET\\b", null, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(Clipped, "\\bSECRET\\b", null, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData("/OC /Hidden BDC " + WrittenSpaces + "EMC\n", "\\bSECRET\\b", null, PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData("/OC /Hidden BDC " + WrittenSpaces + "EMC\n", "\\bSECRET\\b", null, PdfRedactionTextSelection.MatchedGlyphs)]
    [InlineData(SpacedIdentifier, null, "PL.PESEL", PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(SpacedIdentifier, null, "PL.PESEL", PdfRedactionTextSelection.MatchedGlyphs)]
    public void PatternAndEntityRedactionRemovesLetterSpacedText(string content, string? pattern, string? entity, PdfRedactionTextSelection selection) {
        PdfDocument document = PdfDocument.Load(BuildPdf(content + PublicLine));
        var search = new PdfRedactionSearchOptions { TextSelection = selection };
        if (pattern != null) search.AddRegex(pattern);
        if (entity != null) search.AddEntity(entity);

        PdfRedactionPlan plan = document.Redactions.Search(search);

        Assert.True(plan.IsReviewable, string.Join("; ", plan.Findings.Select(static finding => finding.Message)));
        PdfRedactionArea area = Assert.Single(plan.Areas);
        Assert.Equal(entity, area.Entities.FirstOrDefault()?.Scheme);
        PdfRedactionApplyResult result = document.Redactions.Apply(plan);
        Assert.True(result.Evidence.IsVerified, result.Evidence.Summary);
        // Clipped text and the hidden layer count too, so no letter or digit of the match may be left anywhere.
        string left = string.Join("|", PdfReadDocument.Open(result.ToDocument().ToBytes()).Pages[0]
            .GetGlyphTextSpans(includeHiddenOptionalContent: true).Select(static span => span.Text.Trim()).Where(static text => text.Length > 0));
        // Whole-block selection takes the label on the same line as well.
        bool keepsLabel = entity != null && selection == PdfRedactionTextSelection.MatchedGlyphs;
        Assert.Equal(keepsLabel ? "PESEL:|Public summary" : "Public summary", left);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OrdinaryMatchesDoNotCountTowardsTheLimitOfTheLetterSpacedSearch(bool usePattern) {
        PdfDocument document = PdfDocument.Load(BuildPdf(WrittenSpaces + "BT /F1 12 Tf 72 600 Td (secret secret secret) Tj ET\n"),
            new PdfLoadOptions { Limits = new PdfReadLimits { MaxTextSearchMatches = 2 } });
        var search = new PdfRedactionSearchOptions();
        if (usePattern) search.AddRegex("(?i)secret"); else search.AddLiteral("secret");

        PdfRedactionPlan plan = document.Redactions.Search(search);

        Assert.Equal(2, plan.Areas.Count);
    }

    [Theory]
    [InlineData(PdfRedactionTextSelection.LogicalBlocks)]
    [InlineData(PdfRedactionTextSelection.MatchedGlyphs)]
    public void PatternRedactionDoesNotTakePartOfARowOfNumbers(PdfRedactionTextSelection selection) {
        PdfDocument document = PdfDocument.Load(BuildPdf("BT /F1 12 Tf 72 700 Td (Pages 1 2 3 4 5 6 7 8 9) Tj ET\n"));

        Assert.Empty(document.Redactions.Search(new PdfRedactionSearchOptions { TextSelection = selection }.AddRegex("\\d{3}")).Areas);
    }

    private static string PlaceLetters(string text, double x, double y, double gap) {
        var content = new StringBuilder();
        foreach (char letter in text) {
            if (letter != ' ') content.Append(PlaceLetter(letter, x, y));
            x += Widths[letter] * 0.012 + gap;
        }
        return content.ToString();
    }

    private static string PlaceAtPitch(string text, double x, double y, double pitch) {
        var content = new StringBuilder();
        for (int index = 0; index < text.Length; index++)
            content.Append(PlaceLetter(text[index], x + index * pitch + (pitch - Widths[text[index]] * 0.012) / 2, y));
        return content.ToString();
    }

    private static string PlaceLetter(char letter, double x, double y) =>
        string.Format(CultureInfo.InvariantCulture, "BT /F1 12 Tf {0:0.###} {1:0.###} Td ({2}) Tj ET\n", x, y, letter);

    private static byte[] BuildPdf(string content) => Encoding.ASCII.GetBytes(string.Join("\n",
        "%PDF-1.4",
        "1 0 obj", "<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >> >>", "endobj",
        "2 0 obj", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>", "endobj",
        "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /Properties << /Hidden 6 0 R >> >> /Contents 4 0 R >>", "endobj",
        "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content + "endstream", "endobj",
        "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
        "6 0 obj", "<< /Type /OCG /Name (Hidden) >>", "endobj",
        "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF"));
}
