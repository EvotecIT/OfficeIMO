using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Fact]
    public void WavyUnderlineRejectsExcessiveSegmentsFromNegativeTrackingAndJustification() {
        PdfDocument document = PdfDocument.Create()
            .Paragraph(paragraph => {
                paragraph.AddText("A A").UnderlineStyle(OfficeTextDecorationStyle.Wavy).CharacterSpacing(OfficeLength.Points(-100_000));
                paragraph.AddText(new string('B', 120));
            }, OfficeAlignment.Justify);

        Assert.Throws<NotSupportedException>(() => document.ToBytes());
    }

    [Fact]
    public void RichParagraph_ResetColor_ReturnsToDefaultTextColor() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                // ResetColor must restore the configured document color after the red run.
                DefaultTextColor = global::OfficeIMO.OfficeColor.Black
            })
            .Paragraph(p => {
                p.AddText("Before ");
                p.AddText("Red").Color(global::OfficeIMO.OfficeColor.FromNormalizedRgb(1, 0, 0));
                p.AddText("After");
            })
            .ToBytes();

        string content = PdfTestContentText.JoinTextArrays(PdfTestContentText.ReadDecoded(bytes));
        int redText = content.IndexOf("526564", StringComparison.Ordinal);
        int afterText = content.IndexOf("4166746572", StringComparison.Ordinal);

        Assert.True(redText >= 0, "Expected encoded 'Red' text in the generated PDF content stream.");
        Assert.True(afterText > redText, "Expected encoded 'After' text after the red run.");

        int redColorBeforeRed = content.LastIndexOf("1 0 0 rg", redText, StringComparison.Ordinal);
        int blackColorBeforeAfter = content.LastIndexOf("0 0 0 rg", afterText, StringComparison.Ordinal);
        int redColorBeforeAfter = content.LastIndexOf("1 0 0 rg", afterText, StringComparison.Ordinal);

        Assert.True(redColorBeforeRed >= 0, "Expected the red run to emit a red fill color.");
        Assert.True(blackColorBeforeAfter > redText, "Expected ResetColor to emit black/default fill color before the following run.");
        Assert.True(redColorBeforeAfter < blackColorBeforeAfter, "Expected the following run not to inherit the previous red fill color.");
    }

    [Fact]
    public void RichParagraph_FontSize_AppliesOnlyToScopedRuns() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .Paragraph(p => {
                p.AddText("Small");
                p.AddText("Large").FontSize(global::OfficeIMO.OfficeLength.Points(18));
                p.AddText("Normal");
            })
            .ToBytes();

        string content = PdfTestContentText.JoinTextArrays(PdfTestContentText.ReadDecoded(bytes));
        int smallText = content.IndexOf("536D616C6C", StringComparison.Ordinal);
        int largeText = content.IndexOf("4C61726765", StringComparison.Ordinal);
        int normalText = content.IndexOf("4E6F726D616C", StringComparison.Ordinal);

        Assert.True(smallText >= 0, "Expected encoded 'Small' text in the generated PDF content stream.");
        Assert.True(largeText > smallText, "Expected encoded 'Large' text after the default-sized run.");
        Assert.True(normalText > largeText, "Expected encoded 'Normal' text after the large run.");

        int defaultSizeBeforeSmall = content.LastIndexOf("/F1 11 Tf", smallText, StringComparison.Ordinal);
        int largeSizeBeforeLarge = content.LastIndexOf("/F1 18 Tf", largeText, StringComparison.Ordinal);
        int defaultSizeBeforeNormal = content.LastIndexOf("/F1 11 Tf", normalText, StringComparison.Ordinal);

        Assert.True(defaultSizeBeforeSmall >= 0, "Expected the first run to use the paragraph/default font size.");
        Assert.True(largeSizeBeforeLarge > smallText, "Expected FontSize(18) to emit an 18-point font before the scoped run.");
        Assert.True(defaultSizeBeforeNormal > largeText, "Expected ResetFontSize to restore the paragraph/default font size for later runs.");
    }

    [Fact]
    public void RichParagraph_BackgroundColor_RendersBehindScopedRuns() {
        byte[] bytes = PdfDocument.Create()
            .Paragraph(p => {
                p.AddText("Before ");
                p.AddText("Marked").BackgroundColor(global::OfficeIMO.OfficeColor.FromRgb(255, 255, 0));
                p.AddText("After");
            })
            .ToBytes();

        string content = PdfTestContentText.JoinTextArrays(PdfTestContentText.ReadDecoded(bytes));
        int markedText = content.IndexOf("4D61726B6564", StringComparison.Ordinal);
        int afterText = content.IndexOf("4166746572", StringComparison.Ordinal);

        Assert.True(markedText >= 0, "Expected encoded 'Marked' text in the generated PDF content stream.");
        Assert.True(afterText > markedText, "Expected encoded 'After' text after the highlighted run.");

        int highlightFill = content.LastIndexOf("1 1 0 rg", markedText, StringComparison.Ordinal);
        int highlightRect = content.LastIndexOf(" re f", markedText, StringComparison.Ordinal);

        Assert.True(highlightFill >= 0, "Expected the highlighted run to emit a yellow fill color.");
        Assert.True(highlightRect > highlightFill, "Expected the highlighted run to emit a filled rectangle before the text.");
        Assert.Single(Regex.Matches(content, "1 1 0 rg").Cast<Match>());
    }

    [Fact]
    public void RichParagraph_BackgroundColor_MergesMultiWordRunsIntoContinuousHighlight() {
        byte[] bytes = PdfDocument.Create()
            .Paragraph(p => {
                p.AddText("Before ");
                p.AddText("Marked Words").BackgroundColor(global::OfficeIMO.OfficeColor.FromRgb(255, 255, 0));
                p.AddText(" After");
            })
            .ToBytes();

        string content = PdfTestContentText.JoinTextArrays(PdfTestContentText.ReadDecoded(bytes));
        int markedText = content.IndexOf("4D61726B6564", StringComparison.Ordinal);
        int wordsText = content.IndexOf("576F726473", StringComparison.Ordinal);

        Assert.True(markedText >= 0, "Expected encoded 'Marked' text in the generated PDF content stream.");
        Assert.True(wordsText > markedText, "Expected encoded 'Words' text after the first highlighted word.");
        Assert.Single(Regex.Matches(content, "1 1 0 rg").Cast<Match>());
        Match highlightRect = Regex.Match(content, @"1 1 0 rg\s+([0-9.]+) ([0-9.]+) ([0-9.]+) ([0-9.]+) re\s+f");
        Assert.True(highlightRect.Success, "Expected one continuous yellow rectangle for the whole highlighted phrase.");
        double width = double.Parse(highlightRect.Groups[3].Value, CultureInfo.InvariantCulture);
        Assert.True(width > 76D, $"Expected the highlight rectangle to include the space between highlighted words. Width: {width:0.##}.");
    }

    [Fact]
    public void Table_RichTextCell_RendersScopedRunStyles() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11)
            })
            .Table(new[] {
                new[] {
                    PdfTableCell.RichTextCell(new[] {
                        PdfTextRun.Create("Plain "),
                        new PdfTextRun("CellRed", color: global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0)),
                        PdfTextRun.Create(" "),
                        PdfTextRun.Create("CellBold").Bold(),
                        PdfTextRun.Create(" "),
                        PdfTextRun.Create("CellMarked", backgroundColor: global::OfficeIMO.OfficeColor.FromRgb(255, 255, 0)),
                        PdfTextRun.Create(" "),
                        PdfTextRun.Create("CellLarge", fontSize: global::OfficeIMO.OfficeLength.Points(18))
                    })
                }
            }, style: new PdfTableStyle {
                HeaderRowCount = 0
            })
            .ToBytes();

        string content = PdfTestContentText.JoinTextArrays(PdfTestContentText.ReadDecoded(bytes));
        int redText = content.IndexOf("43656C6C526564", StringComparison.Ordinal);
        int boldText = content.IndexOf("43656C6C426F6C64", StringComparison.Ordinal);
        int markedText = content.IndexOf("43656C6C4D61726B6564", StringComparison.Ordinal);
        int largeText = content.IndexOf("43656C6C4C61726765", StringComparison.Ordinal);

        Assert.True(redText >= 0, "Expected encoded rich table cell red text in the PDF content stream.");
        Assert.True(boldText > redText, "Expected encoded bold table cell text after the red run.");
        Assert.True(markedText > boldText, "Expected encoded highlighted table cell text after the bold run.");
        Assert.True(largeText > markedText, "Expected encoded large table cell text after the highlighted run.");

        Assert.True(content.LastIndexOf("1 0 0 rg", redText, StringComparison.Ordinal) >= 0, "Expected rich table cell color to emit a red fill color.");
        Assert.True(content.LastIndexOf("/F2 11 Tf", boldText, StringComparison.Ordinal) >= 0, "Expected rich table cell bold run to use the bold font resource.");
        Assert.True(content.LastIndexOf("1 1 0 rg", markedText, StringComparison.Ordinal) >= 0, "Expected rich table cell highlight to emit a yellow fill color.");
        Assert.True(content.LastIndexOf("/F1 18 Tf", largeText, StringComparison.Ordinal) >= 0, "Expected rich table cell font size to emit an 18-point run.");
    }

    [Fact]
    public void RichText_RejectsNullRunTextBeforeRendering() {
        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText(null!)));

        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText(null!).Bold()));

        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText(null!).Italic()));

        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText(null!).Underline()));

        Assert.Throws<ArgumentNullException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText(null!).Strikethrough()));

        Assert.Throws<ArgumentNullException>(() =>
            PdfTextRun.Create(null!));
    }

    [Fact]
    public void RichText_RejectsInvalidBaselineValuesBeforeRendering() {
        var exception = Assert.Throws<ArgumentException>(() =>
            new PdfTextRun("Invalid baseline", baseline: (OfficeTextBaseline)99));

        Assert.Equal("baseline", exception.ParamName);
        Assert.Contains("PDF text baseline must be Normal, Superscript, or Subscript.", exception.Message, StringComparison.Ordinal);

        var builderException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create().Paragraph(p => p.AddText("Invalid baseline").Baseline((OfficeTextBaseline)99)));

        Assert.Equal("baseline", builderException.ParamName);
        Assert.Contains("PDF text baseline must be Normal, Superscript, or Subscript.", builderException.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RichText_RendersSuperscriptAndSubscriptWithTextRise() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(14)
            })
            .Paragraph(p => {
                p.AddText("Base");
                p.AddHyperlink("SUP", "https://example.com/sup").Superscript();
                p.AddText("Mid");
                p.AddText("SUB").Subscript();
                p.AddText("End");
            })
            .ToBytes();

        string content = PdfTestContentText.ReadDecoded(bytes);
        Assert.Contains("/URI (https://example.com/sup)", content);
        // 14pt superscript is set at 9pt and raised 4.5pt: two thirds and a third, rounded down to whole
        // half points. Subscript is set at 0.65 of the size.
        Assert.Contains("4.5 Ts", content);
        Assert.Contains("-2.52 Ts", content);
        Assert.Contains("0 Ts", content);
        Assert.Contains("/F1 9 Tf", content);
        Assert.Contains("/F1 9.1 Tf", content);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var letters = pdf.GetPage(1).Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .OrderBy(letter => letter.StartBaseLine.X)
            .ToList();

        double baseY = AverageBaselineY(letters, "Base");
        double superY = AverageBaselineY(letters, "SUP");
        double midY = AverageBaselineY(letters, "Mid");
        double subY = AverageBaselineY(letters, "SUB");

        Assert.InRange(Math.Abs(baseY - midY), 0, 0.75);
        Assert.True(superY > baseY + 3.5, $"Expected superscript text to rise above the normal baseline. Base: {baseY:0.##}, super: {superY:0.##}.");
        Assert.True(subY < baseY - 1.5, $"Expected subscript text to sit below the normal baseline. Base: {baseY:0.##}, sub: {subY:0.##}.");
    }

    [Fact]
    public void ParagraphBlocks_SnapshotRunsIntoReadOnlyCollections() {
        var runs = new List<PdfTextRun> {
            PdfTextRun.Create("Stable alpha"),
            PdfTextRun.Create("Stable beta").Bold()
        };
        var paragraphStyle = new PdfParagraphStyle {
            LineHeight = 1.6,
            IndentStart = global::OfficeIMO.OfficeLength.Points(4),
            IndentEnd = global::OfficeIMO.OfficeLength.Points(5),
            FirstLineIndent = global::OfficeIMO.OfficeLength.Points(3),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(6),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(7),
            KeepTogether = true,
            KeepWithNext = true,
            WidowControl = true
        };

        var paragraph = new RichParagraphBlock(runs, OfficeAlignment.Left, null, paragraphStyle);

        runs[0] = PdfTextRun.Create("Mutated alpha");
        runs.Add(PdfTextRun.Create("Late gamma"));
        paragraphStyle.LineHeight = 2.2;
        paragraphStyle.IndentStart = global::OfficeIMO.OfficeLength.Points(20);
        paragraphStyle.IndentEnd = global::OfficeIMO.OfficeLength.Points(21);
        paragraphStyle.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(22);
        paragraphStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(22);
        paragraphStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(23);
        paragraphStyle.KeepTogether = false;
        paragraphStyle.KeepWithNext = false;
        paragraphStyle.WidowControl = false;

        Assert.Equal(new[] { "Stable alpha", "Stable beta" }, paragraph.Runs.Select(run => run.Text).ToArray());
        Assert.False(paragraph.Runs is List<PdfTextRun>);
        Assert.Equal(1.6, paragraph.Style!.LineHeight);
        Assert.Equal(4, paragraph.Style.IndentStart.ToPoints());
        Assert.Equal(5, paragraph.Style.IndentEnd.ToPoints());
        Assert.Equal(3, paragraph.Style.FirstLineIndent.ToPoints());
        Assert.Equal(6, paragraph.Style.SpacingBefore.GetValueOrDefault().ToPoints());
        Assert.Equal(7, (paragraph.Style.SpacingAfter?.ToPoints()));
        Assert.True(paragraph.Style.KeepTogether);
        Assert.True(paragraph.Style.KeepWithNext);
        Assert.True(paragraph.Style.WidowControl);
    }


}
