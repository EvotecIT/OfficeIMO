using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;
using Letter = UglyToad.PdfPig.Content.Letter;

namespace OfficeIMO.Tests.Pdf;

public class PdfParagraphAutoDirectionTests {
    private const string Hebrew = "אבג דא";
    private const double Tolerance = 1D;

    [Fact]
    public void ParagraphStartingWithRightToLeftTextStartsAtTheRightMargin() {
        (Letter[] letters, double left, double right) = Render(Hebrew, align: null);

        Assert.InRange(right - letters.Max(static letter => letter.EndBaseLine.X), -Tolerance, Tolerance);
        Assert.True(letters.Min(static letter => letter.StartBaseLine.X) > left + 100D);
    }

    [Fact]
    public void ParagraphStartingWithLeftToRightTextStaysAtTheLeftMargin() {
        (Letter[] letters, double left, _) = Render("A " + Hebrew, align: null);

        Assert.InRange(letters.Min(static letter => letter.StartBaseLine.X) - left, -Tolerance, Tolerance);
    }

    [Theory]
    [InlineData(OfficeAlignment.Left)]
    [InlineData(OfficeAlignment.End)]
    public void ExplicitAlignmentWinsOverTheDetectedDirection(OfficeAlignment align) {
        // End is the left edge of a right-to-left paragraph; Left stays left.
        (Letter[] letters, double left, _) = Render(Hebrew, align);

        Assert.InRange(letters.Min(static letter => letter.StartBaseLine.X) - left, -Tolerance, Tolerance);
    }

    [Theory]
    [InlineData(OfficeTextDirection.RightToLeft, "AAAA " + Hebrew)]
    [InlineData(OfficeTextDirection.LeftToRight, Hebrew + " AAAA")]
    public void AuthoredDirectionOverridesTheFirstStrongCharacter(OfficeTextDirection direction, string text) {
        PdfCreateOptions options = CreateOptions();
        PdfDocument document = PdfDocument.Create(options);
        PdfParagraph paragraph = document.AddParagraph(text);
        paragraph.BaseDirection(direction);
        paragraph.AddLineBreak();
        paragraph.AddText("AAAA");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var lines = pdf.GetPage(1).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(static letter => Math.Round(letter.StartBaseLine.Y, 2)).ToArray();
        Assert.Equal(2, lines.Length);
        foreach (var line in lines) {
            double gap = direction == OfficeTextDirection.RightToLeft
                ? options.PageWidth.ToPoints() - options.MarginRight.ToPoints() - line.Max(static letter => letter.EndBaseLine.X)
                : line.Min(static letter => letter.StartBaseLine.X) - options.MarginLeft.ToPoints();
            Assert.InRange(gap, -Tolerance, Tolerance);
        }
    }

    [Theory]
    [InlineData("123!", "!123", false)]
    [InlineData("123!", "!123", true)]
    [InlineData("123.45!", "!123.45", false)]
    [InlineData("123.45!", "!123.45", true)]
    [InlineData("A123!", "!A123", false)]
    public void AuthoredRightToLeftDirectionKeepsDigitsTogetherAndMovesTrailingPunctuation(
        string logical, string visual, bool embedFont) {
        var options = new PdfCreateOptions();
        if (embedFont) {
            options.FontFamily(new PdfEmbeddedFontFamily("Directional Figures",
                ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '!', '.', '1', '2', '3', '4', '5', 'A')));
        }
        var document = PdfDocument.Create(options);
        document.AddParagraph(logical).BaseDirection(OfficeTextDirection.RightToLeft);
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        string painted = string.Concat(pdf.GetPage(1).Letters
            .OrderBy(static letter => letter.StartBaseLine.X).Select(static letter => letter.Value));
        Assert.Equal(visual, painted);
        Assert.Equal(logical, PdfDocument.Load(bytes).ExtractText().Trim());
    }

    [Theory]
    [InlineData("A", "123!", "!A123")]
    [InlineData("!A", "B?", "?AB!")]
    public void AuthoredRightToLeftDirectionResolvesWeakAndNeutralCharactersAcrossStyles(
        string first, string second, string visual) {
        var document = PdfDocument.Create();
        PdfParagraph paragraph = document.AddParagraph().BaseDirection(OfficeTextDirection.RightToLeft);
        paragraph.AddText(first).SetBold();
        paragraph.AddText(second);
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        string painted = string.Concat(pdf.GetPage(1).Letters
            .OrderBy(static letter => letter.StartBaseLine.X).Select(static letter => letter.Value));
        Assert.Equal(visual, painted);
        Assert.Equal(first + second, PdfDocument.Load(bytes).ExtractText().Trim());
    }

    [Fact]
    public void DetectedRightToLeftDirectionKeepsDigitsTogetherAndMovesTrailingPunctuation() {
        var options = new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Directional Figures",
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '!', '1', '2', '3', 0x05D0, 0x05D1)));
        var document = PdfDocument.Create(options);
        document.AddParagraph("אב 123!");
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        string painted = string.Concat(pdf.GetPage(1).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value))
            .OrderBy(static letter => letter.StartBaseLine.X).Select(static letter => letter.Value));
        Assert.Equal("!123בא", painted);
    }

    [Fact]
    public void AuthoredRightToLeftStartUsesTheMirroredGlyphAdvance() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithScalarAdvances(new Dictionary<int, ushort> {
            ['('] = 900, [')'] = 250, ['1'] = 600, ['2'] = 600, ['3'] = 600
        });
        var options = new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Directional Figures", font));
        var document = PdfDocument.Create(options);
        document.AddParagraph("123)").BaseDirection(OfficeTextDirection.RightToLeft);
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double right = options.PageWidth.ToPoints() - options.MarginRight.ToPoints();
        Assert.InRange(right - pdf.GetPage(1).Letters.Max(static letter => letter.EndBaseLine.X), -Tolerance, Tolerance);
        Assert.Equal("123)", PdfDocument.Load(bytes).ExtractText().Trim());
    }

    [Fact]
    public void AuthoredRightToLeftSingleMirroredGlyphExtractsAsWritten() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithScalarAdvances(new Dictionary<int, ushort> {
            ['('] = 900, [')'] = 250
        });
        var document = PdfDocument.Create(new PdfCreateOptions().FontFamily(new PdfEmbeddedFontFamily("Directional Figures", font)));
        document.AddParagraph(")").BaseDirection(OfficeTextDirection.RightToLeft);
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal(")", PdfDocument.Load(bytes).ExtractText().Trim());
    }

    [Fact]
    public void AuthoredRightToLeftDirectionKeepsNeutralResolutionAcrossSoftWraps() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(OfficeLength.Points(187), OfficeLength.Points(792)),
                Margins = { Left = OfficeLength.Points(72), Right = OfficeLength.Points(72) }
            }
        };
        var document = PdfDocument.Create(options);
        document.AddParagraph("A 123! BBBB").BaseDirection(OfficeTextDirection.RightToLeft);
        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var lines = pdf.GetPage(1).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(static letter => Math.Round(letter.StartBaseLine.Y, 2))
            .OrderByDescending(static line => line.Key).ToArray();
        Assert.Equal(2, lines.Length);
        Assert.Equal("A123!", string.Concat(lines[0].OrderBy(static letter => letter.StartBaseLine.X)
            .Select(static letter => letter.Value)));
        Assert.Equal("BBBB", string.Concat(lines[1].Select(static letter => letter.Value)));
    }

    [Fact]
    public void RightToLeftLineAfterALineBreakKeepsTheParagraphLeftToRightStart() {
        // A line break does not start a new paragraph, so the Hebrew line still starts at the left margin.
        PdfCreateOptions options = CreateOptions();
        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => { p.AddText("AAAA"); p.AddLineBreak(); p.AddText(Hebrew); })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Letter[] hebrew = pdf.GetPage(1).Letters.Where(static letter => letter.Value.Length > 0 && letter.Value[0] >= 0x05D0).ToArray();
        Assert.NotEmpty(hebrew);
        Assert.InRange(hebrew.Min(static letter => Math.Min(letter.StartBaseLine.X, letter.EndBaseLine.X)) - options.MarginLeft.ToPoints(), -Tolerance, Tolerance);
    }

    [Fact]
    public void ParagraphContinuedOnTheNextPageKeepsItsRightToLeftStart() {
        // The paragraph starts with Hebrew, so its Latin continuation on page 2 still ends at the right margin.
        string text = Hebrew + string.Concat(Enumerable.Repeat(" AAAA", 4000));
        PdfCreateOptions options = CreateOptions();
        PdfDocument document = PdfDocument.Create(options);
        document.AddParagraph(text);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 1);
        double right = options.PageWidth.ToPoints() - options.MarginRight.ToPoints();
        Letter[] continuation = pdf.GetPage(2).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.InRange(right - continuation.Max(static letter => letter.EndBaseLine.X), -Tolerance, Tolerance);
    }

    [Fact]
    public void FootnoteContinuedOnTheNextPageKeepsItsRightToLeftStart() {
        string text = Hebrew + string.Concat(Enumerable.Repeat(" AAAA", 3000));
        PdfCreateOptions options = CreateOptions();
        PdfDocument document = PdfDocument.Create(options);
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph(text));
        document.Content.Paragraph(body => body.AddRuns(new[] { PdfTextRun.Create("A").WithFootnoteReference(note) }));

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 1);
        double right = options.PageWidth.ToPoints() - options.MarginRight.ToPoints();
        Letter[] continuation = pdf.GetPage(pdf.NumberOfPages).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.InRange(right - continuation.Max(static letter => letter.EndBaseLine.X), -Tolerance, Tolerance);
    }

    [Fact]
    public void RightToLeftTextAddedAfterAnEarlierRenderStillStartsAtTheRightMargin() {
        // The paragraph has no strong character when it is first rendered; Hebrew added afterwards decides its direction.
        PdfCreateOptions options = CreateOptions();
        PdfDocument document = PdfDocument.Create(options);
        PdfParagraph paragraph = document.AddParagraph("  ");
        document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        paragraph.AddText(Hebrew);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Letter[] letters = pdf.GetPage(1).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.NotEmpty(letters);
        Assert.True(letters.Min(static letter => letter.StartBaseLine.X) > options.MarginLeft.ToPoints() + 100D);
    }

    [Fact]
    public void HeaderAndFooterRunsReadFromRightToLeft() {
        byte[] bytes = PdfDocument.Create(CreateOptions())
            .Header(header => header.Text(text => text.Text("אב").Text(" AA AA ").Text("גד")))
            .Footer(footer => footer.Zones(null, null, "אב AA AA גד"))
            .Paragraph(p => p.AddText("A"))
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        foreach (bool header in new[] { true, false }) {
            var line = page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value) && (header ? letter.StartBaseLine.Y > page.Height - 60D : letter.StartBaseLine.Y < 60D))
                .OrderBy(static letter => Math.Min(letter.StartBaseLine.X, letter.EndBaseLine.X));
            Assert.Equal("דגAAAAבא", string.Concat(line.Select(static letter => letter.Value)));
        }
    }

    [Fact]
    public void EachHeaderParagraphHasItsOwnDirectionOnAllItsLines() {
        // The long paragraph wraps, and all its lines read from right to left, also those without a Hebrew letter.
        byte[] bytes = PdfDocument.Create(CreateOptions())
            .Header(header => header.Text("אב\nAA."))
            .Footer(footer => footer.Text("אב" + string.Concat(Enumerable.Repeat(" AAAA", 60)) + "."))
            .Paragraph(p => p.AddText("A"))
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        string[] Lines(Func<double, bool> inside) => page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value) && inside(letter.StartBaseLine.Y))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.OrderBy(letter => Math.Min(letter.StartBaseLine.X, letter.EndBaseLine.X)).Select(letter => letter.Value))).ToArray();

        Assert.Equal(new[] { "בא", "AA." }, Lines(y => y > page.Height - 60D));
        string[] footer = Lines(y => y < 60D);
        Assert.True(footer.Length > 1);
        Assert.EndsWith("בא", footer[0], StringComparison.Ordinal);
        Assert.StartsWith(".A", footer[footer.Length - 1], StringComparison.Ordinal);
    }

    private static PdfCreateOptions CreateOptions() {
        var options = new PdfCreateOptions()
            .FontFamily(new PdfEmbeddedFontFamily("Auto Direction",
                ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', '.', 'A', 0x05D0, 0x05D1, 0x05D2, 0x05D3)));
        options.TextShapingMode = PdfTextShapingMode.UnicodeScalar;
        return options;
    }

    // The first run is painted in two parts, on both sides of the second, so the line has more parts than runs.
    [Fact]
    public void LinkAfterATabKeepsItsAreaBesideTextInBothDirections() {
        PdfCreateOptions options = CreateOptions();
        options.ContentDirection = OfficeTextDirection.RightToLeft;
        PdfDocument document = PdfDocument.Create(options).Bookmark("details").Paragraph(paragraph => paragraph.AddRuns(new[] {
            PdfTextRun.Create("אבA"), PdfTextRun.Create("AA", color: OfficeColor.Red), PdfTextRun.LinkToBookmark("A", "details", contents: "Entry"),
            PdfTextRun.Tab(), PdfTextRun.LinkToBookmark("AA", "details", contents: "Entry")
        }));

        byte[] bytes = document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        // In right-to-left text the two parts of the link keep an area each.
        Assert.Equal(2, PdfInspector.Inspect(bytes).LinkAnnotations.Count);
    }

    private static (Letter[] Letters, double Left, double Right) Render(string text, OfficeAlignment? align) {
        PdfCreateOptions options = CreateOptions();
        PdfDocument document = PdfDocument.Create(options);
        if (align.HasValue) document.AddParagraph(text, align.Value);
        else document.AddParagraph(text);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Letter[] letters = pdf.GetPage(1).Letters.Where(static letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.NotEmpty(letters);
        return (letters, options.MarginLeft.ToPoints(), options.PageWidth.ToPoints() - options.MarginRight.ToPoints());
    }
}
