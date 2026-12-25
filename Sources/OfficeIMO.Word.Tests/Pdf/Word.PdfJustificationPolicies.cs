using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Letter = UglyToad.PdfPig.Content.Letter;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("WordTests")]
public sealed class WordPdfJustificationPolicyTests {
    [Theory]
    [InlineData("absent", "body", true)]
    [InlineData("false", "body", true)]
    [InlineData("true", "body", false)]
    [InlineData("implicit", "body", false)]
    [InlineData("absent", "footnote", true)]
    [InlineData("true", "footnote", false)]
    public void SaveAsPdf_JustifiedSoftBreakRespectsSourceExpansionSetting(string sourceValue, string container, bool expands) {
        using WordDocument document = WordDocument.Create();
        if (sourceValue != "absent") {
            W.DoNotExpandShiftReturn suppression = new();
            if (sourceValue != "implicit")
                suppression.Val = new OnOffValue(sourceValue == "true");
            WordPartXml.EditSettings(document, settings => settings.GetFirstChild<W.Compatibility>()!.PrependChild(suppression));
        }
        W.Paragraph paragraph = CreateJustificationPolicyParagraph(W.JustificationValues.Both);
        if (container == "footnote") {
            document.AddParagraph("Reference").AddFootnote("Temporary");
            WordPartXml.EditFootnotes(document, footnotes => {
                W.Footnote note = footnotes.Elements<W.Footnote>()
                    .Single(item => item.Type == null && item.Id?.Value > 0);
                note.RemoveAllChildren<W.Paragraph>();
                note.Append(paragraph);
            });
        } else {
            document.AddParagraph();
            WordPartXml.EditBody(document, body => {
                W.Paragraph target = body.Elements<W.Paragraph>().Last();
                target.InsertAfterSelf(paragraph);
                target.Remove();
            });
        }

        using var pdf = PdfPigDocument.Open(ConvertJustificationPolicyDocument(document));
        List<Letter> firstLine = JustificationPolicyLine(pdf, "Alphabetagamma");
        double width = firstLine.Last().EndBaseLine.X - firstLine.First().StartBaseLine.X;
        if (expands)
            Assert.InRange(width, 239.95D, 240.05D);
        else
            Assert.InRange(width, 80D, 140D);
        List<Letter> lastLine = JustificationPolicyLine(pdf, "Shortfinalwords");
        Assert.InRange(lastLine.Last().EndBaseLine.X - lastLine.First().StartBaseLine.X, 70D, 140D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_DistributedParagraphExpandsWithinWordsOnExplicitAndFinalLines(bool suppressShiftReturn) {
        using WordDocument document = WordDocument.Create();
        if (suppressShiftReturn)
            WordPartXml.EditSettings(document, settings =>
                settings.GetFirstChild<W.Compatibility>()!.PrependChild(new W.DoNotExpandShiftReturn { Val = true }));
        document.AddParagraph();
        W.Paragraph paragraph = CreateJustificationPolicyParagraph(W.JustificationValues.Distribute);
        WordPartXml.EditBody(document, body => {
            W.Paragraph target = body.Elements<W.Paragraph>().Last();
            target.InsertAfterSelf(paragraph);
            target.Remove();
        });

        using var pdf = PdfPigDocument.Open(ConvertJustificationPolicyDocument(document));
        foreach (string text in new[] { "Alphabetagamma", "Shortfinalwords" }) {
            List<Letter> line = JustificationPolicyLine(pdf, text);
            Assert.InRange(line.Last().EndBaseLine.X - line.First().StartBaseLine.X, 239.95D, 240.05D);
            // The first two glyphs belong to the same word: word spacing alone cannot satisfy this.
            Assert.True(line[1].StartBaseLine.X - line[0].EndBaseLine.X > 3D);
        }
    }

    [Fact]
    public void SaveAsPdf_TableParagraphRetainsItsOwnExplicitAndFinalLinePolicies() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Edit(xml => xml.TableProperties!.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Dxa, Width = "4800" });
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4800) * 635)));
        W.Paragraph paragraph = CreateJustificationPolicyParagraph(W.JustificationValues.Both);
        W.Paragraph edge = CreateJustificationPolicyParagraph(W.JustificationValues.Right);
        edge.RemoveAllChildren<W.Run>();
        edge.Append(new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Helvetica", HighAnsi = "Helvetica" },
            new W.FontSize { Val = "24" }), new W.Text("RIGHTEDGE")));
        cell.Edit(xml => {
            W.Paragraph original = xml.Elements<W.Paragraph>().First();
            original.InsertAfterSelf(paragraph);
            original.Remove();
            paragraph.InsertAfterSelf(edge);
        });

        using var pdf = PdfPigDocument.Open(ConvertJustificationPolicyDocument(document));
        List<Letter> first = JustificationPolicyLine(pdf, "Alphabetagamma");
        List<Letter> final = JustificationPolicyLine(pdf, "Shortfinalwords");
        List<Letter> right = JustificationPolicyLine(pdf, "RIGHTEDGE");
        Assert.Equal(right.Last().EndBaseLine.X, first.Last().EndBaseLine.X, 2);
        Assert.InRange(final.Last().EndBaseLine.X - final.First().StartBaseLine.X, 70D, 140D);
        Assert.True(right.Last().EndBaseLine.X - final.Last().EndBaseLine.X > 50D,
            $"Expanded edge {right.Last().EndBaseLine.X}, source-final edge {final.Last().EndBaseLine.X}.");
    }

    private static W.Paragraph CreateJustificationPolicyParagraph(W.JustificationValues alignment) => new(
        new W.ParagraphProperties(
            new W.SpacingBetweenLines { Before = "0", After = "0", Line = "280", LineRule = W.LineSpacingRuleValues.Exact },
            new W.Justification { Val = alignment }),
        new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Helvetica", HighAnsi = "Helvetica" }, new W.FontSize { Val = "24" }),
            new W.Text("Alpha beta gamma"), new W.Break(), new W.Text("Short final words")));

    private static List<Letter> JustificationPolicyLine(PdfPigDocument pdf, string expectedText) {
        var lines = pdf.GetPages().SelectMany(page => page.Letters)
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2))
            .Select(line => line.OrderBy(letter => letter.StartBaseLine.X).ToList());
        return Assert.Single(lines, line => string.Concat(line.Select(letter => letter.Value)) == expectedText);
    }

    private static byte[] ConvertJustificationPolicyDocument(WordDocument document) {
        Assert.Empty(document.ValidateDocument());
        string body = WordPartXml.Document(document).OuterXml;
        string settings = WordPartXml.Settings(document)!.OuterXml;
        string? notes = WordPartXml.Footnotes(document)?.OuterXml;
        byte[] bytes = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(320)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)),
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes();
        Assert.Equal(body, WordPartXml.Document(document).OuterXml);
        Assert.Equal(settings, WordPartXml.Settings(document)!.OuterXml);
        Assert.Equal(notes, WordPartXml.Footnotes(document)?.OuterXml);
        Assert.Empty(document.ValidateDocument());
        return bytes;
    }

    // The first line needs 34 Courier characters, 4.8pt more than the frame, from the three spaces before "bbbb".
    [Theory]
    [InlineData("14", true, true, true)]
    [InlineData("14", true, false, false)]
    [InlineData("14", false, true, false)]
    [InlineData("15", true, true, false)]
    // A justified line squeezes only to end the paragraph; with more text after it, it stretches instead.
    [InlineData("14", true, true, true, "both", "aaaaaaaaa aaaaaaaaa aaaaaaaaa bbbb")]
    [InlineData("14", true, true, false, "both")]
    [InlineData("14", true, false, false, "both", "aaaaaaaaa aaaaaaaaa aaaaaaaaa bbbb")]
    public void SaveAsPdf_OlderEastAsianSpacingSqueezesALineThatDoesNotStretch(string mode, bool compress, bool balance, bool onFirstLine,
        string alignment = "left", string text = "aaaaaaaaa aaaaaaaaa aaaaaaaaa bbbb cccc") {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode == "14" ? WordCompatibilityMode.Word2010 : WordCompatibilityMode.Word2013;
        WordPartXml.EditSettings(document, settings => {
            W.Compatibility compatibility = settings.GetFirstChild<W.Compatibility>()!;
            settings.RemoveAllChildren<W.CharacterSpacingControl>();
            compatibility.InsertBeforeSelf(new W.CharacterSpacingControl {
                Val = compress ? W.CharacterSpacingValues.CompressPunctuation : W.CharacterSpacingValues.DoNotCompress });
            if (balance) compatibility.PrependChild(new W.BalanceSingleByteDoubleByteWidth());
        });
        document.AddParagraph();
        WordPartXml.EditBody(document, body => {
            W.Paragraph target = body.Elements<W.Paragraph>().Last();
            target.InsertAfterSelf(new W.Paragraph(
                new W.ParagraphProperties(new W.Justification { Val = alignment == "both" ? W.JustificationValues.Both : W.JustificationValues.Left }),
                new W.Run(
                new W.RunProperties(new W.RunFonts { Ascii = "Courier", HighAnsi = "Courier" }, new W.FontSize { Val = "24" }),
                new W.Text(text))));
            target.Remove();
        });

        using var pdf = PdfPigDocument.Open(ConvertJustificationPolicyDocument(document));
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(onFirstLine, words.First().Letters[0].StartBaseLine.Y - words.Single(word => word.Text == "bbbb").Letters[0].StartBaseLine.Y < 1D);
    }

    // 240pt holds 33 Courier characters at 12pt.
    // 35 characters with two spaces overflow by 12pt, one em: WordPerfect justification squeezes "bbb" in.
    // 35 characters with four spaces need 12pt, more than the spaces' own 7.2pt allowance but within the fixed one.
    // 35 characters with one space would need more than that space's width, so the word wraps.
    [Theory]
    [InlineData(true, "aaaaaaaaaaaaaaa aaaaaaaaaaaaaaa bbb cccc dddd eeee ffff gggg", "bbb", true)]
    [InlineData(false, "aaaaaaaaaaaaaaa aaaaaaaaaaaaaaa bbb cccc dddd eeee ffff gggg", "bbb", false)]
    [InlineData(true, "aaaaaaaa aaaaaaaa aaaaaa aaaaaa bbb cccc dddd eeee ffff", "bbb", true)]
    [InlineData(true, "aaaaaaaaaaaaaaaaaaaa bbbbbbbbbbbbbb cccc dddd eeee ffff", "bbbbbbbbbbbbbb", false)]
    // A frame five points narrower makes the overflow 17pt, more than Word squeezes in.
    [InlineData(true, "aaaaaaaa aaaaaaaa aaaaaa aaaaaa bbb cccc dddd eeee ffff", "bbb", false, "100")]
    public void SaveAsPdf_WordPerfectJustificationSqueezesAnOverflowingWordOntoTheLine(bool wordPerfect, string text, string word,
        bool onFirstLine, string rightIndent = "0") {
        using var pdf = RenderWordPerfectJustification(wordPerfect, "Courier", text, rightIndent);
        var words = pdf.GetPage(1).GetWords().ToList();
        var first = words.First(item => item.Text.StartsWith("aaaa", StringComparison.Ordinal));
        var probe = Assert.Single(words, item => item.Text == word);
        Assert.Equal(onFirstLine, Math.Abs(first.BoundingBox.Bottom - probe.BoundingBox.Bottom) < 1D);
        // A squeezed line stays inside the frame and its words never overlap.
        var line = words.Where(item => Math.Abs(item.BoundingBox.Bottom - first.BoundingBox.Bottom) < 1D).OrderBy(item => item.BoundingBox.Left).ToList();
        Assert.True(line[line.Count - 1].BoundingBox.Right <= 270.5D);
        for (int index = 1; index < line.Count; index++) Assert.True(line[index].BoundingBox.Left >= line[index - 1].BoundingBox.Right);
    }

    // Spaces of a proportional font first give up a quarter of their width; every character of the line shares the rest.
    // A fixed-pitch font keeps one pitch, so its characters share all of it.
    [Theory]
    [InlineData("Courier", "aaaaaaaa aaaaaaaa aaaaaa aaaaaa bbb aaaa aaaa", 0D)]
    [InlineData("Arial", "aaaaaaaa aaaaaaaa aaaaaaaa aaaaaaaa bbb aaaa aaaa", 0.25D)]
    public void SaveAsPdf_WordPerfectJustificationSqueezesEveryCharacter(string font, string text, double spaceShare) {
        using var pdf = RenderWordPerfectJustification(true, font, text, "0");
        var words = pdf.GetPage(1).GetWords().Where(word => word.Text[0] is 'a' or 'b').ToList();
        (double Letter, double Space) Advances(UglyToad.PdfPig.Content.Word left, UglyToad.PdfPig.Content.Word right) {
            var last = left.Letters[left.Letters.Count - 1].StartBaseLine.X;
            double letter = (last - left.Letters[0].StartBaseLine.X) / (left.Letters.Count - 1);
            return (letter, right.Letters[0].StartBaseLine.X - last - letter);
        }

        Assert.Equal(words[0].Letters[0].StartBaseLine.Y, words[4].Letters[0].StartBaseLine.Y, 3);
        var squeezed = Advances(words[0], words[1]);
        var natural = Advances(words[5], words[6]);
        Assert.InRange(natural.Letter - squeezed.Letter, 0.05D, 1D);
        Assert.Equal(natural.Space * spaceShare, natural.Space - squeezed.Space - (natural.Letter - squeezed.Letter), 1);
    }

    // The text after a tab starts at its tab stop, 36 points in, and only that text is squeezed.
    [Fact]
    public void SaveAsPdf_WordPerfectJustificationKeepsTheTextBeforeATab() {
        using var pdf = RenderWordPerfectJustification(true, "Courier", "xxx\taaaaaaaa aaaaaaaa aaaaaaa bbbb cccc dddd", "0");
        var words = pdf.GetPage(1).GetWords().ToList();
        var before = Assert.Single(words, word => word.Text == "xxx");
        var field = words.First(word => word.Text == "aaaaaaaa");
        Assert.Equal(before.Letters[0].StartBaseLine.Y, Assert.Single(words, word => word.Text == "bbbb").Letters[0].StartBaseLine.Y, 3);
        Assert.Equal(14.4D, before.Letters[2].StartBaseLine.X - before.Letters[0].StartBaseLine.X, 2);
        Assert.Equal(36D, field.Letters[0].StartBaseLine.X - before.Letters[0].StartBaseLine.X, 2);
        Assert.InRange(field.Letters[7].StartBaseLine.X - field.Letters[0].StartBaseLine.X, 45D, 50D);
    }

    private static PdfPigDocument RenderWordPerfectJustification(bool wordPerfect, string font, string text, string rightIndent) {
        using WordDocument document = WordDocument.Create();
        if (wordPerfect)
            WordPartXml.EditSettings(document, settings => settings.GetFirstChild<W.Compatibility>()!.PrependChild(new W.WordPerfectJustification()));
        var run = new W.Run(new W.RunProperties(new W.RunFonts { Ascii = font, HighAnsi = font }, new W.FontSize { Val = "24" }));
        foreach (string part in text.Split('\t')) {
            if (run.Elements<W.Text>().Any()) run.Append(new W.TabChar());
            run.Append(new W.Text(part));
        }
        var paragraph = new W.Paragraph(
            new W.ParagraphProperties(new W.Indentation { Right = rightIndent }, new W.Justification { Val = W.JustificationValues.Both }), run);
        document.AddParagraph();
        WordPartXml.EditBody(document, body => {
            W.Paragraph target = body.Elements<W.Paragraph>().Last();
            target.InsertAfterSelf(paragraph);
            target.Remove();
        });

        return PdfPigDocument.Open(ConvertJustificationPolicyDocument(document));
    }
}
