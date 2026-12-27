using System.Text;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class RichParagraphWrappingHyphenationTests {
    [Fact]
    public void AutomaticHyphenationClonesUseTheirOwnLanguageAndCanBeOverridden() {
        var original = new PdfCreateOptions { Language = "en-US" }.AutomaticHyphenation();
        PdfCreateOptions clone = original.Clone();
        clone.Language = "zz";
        Assert.Empty(clone.TextHyphenationCallback!("hyphenation"));
        Assert.NotEmpty(original.TextHyphenationCallback!("hyphenation"));
        clone.Language = "en-US";
        original.Language = "zz";
        Assert.NotEmpty(clone.TextHyphenationCallback!("hyphenation"));
        clone.TextHyphenation(_ => new[] { 1 });
        Assert.Equal(new[] { 1 }, clone.Clone().TextHyphenationCallback!("hyphenation"));
    }

    [Fact]
    public void HyphenationDictionary_NormalizesEntriesAndHonorsPrefixSuffixLimits() {
        var dictionary = new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(new[] {
            "ty-pog-ra-phy",
            "TYPOG-RAPHY"
        }, minimumPrefixLength: 2, minimumSuffixLength: 2);

        Assert.Equal(1, dictionary.Count);
        Assert.True(dictionary.Contains("Typography"));
        Assert.Equal(new[] { 2, 5, 7 }, dictionary.GetBreakpoints("typography"));
        Assert.Throws<ArgumentException>(() => new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(new[] { "-invalid" }));
        Assert.Throws<ArgumentException>(() => new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(new[] { "a-b" }, minimumPrefixLength: 2));
    }

    [Fact]
    public void PdfHyphenationAcceptsSharedLexiconAndCallback() {
        string[] entries = { "ty-pog-ra-phy", "de-ter-min-is-tic" };
        var shared = new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(entries, minimumPrefixLength: 1, minimumSuffixLength: 1);
        var options = new PdfCreateOptions().UseTextHyphenationDictionary(shared);
        Assert.Equal(shared.GetBreakpoints("TYPOGRAPHY"), options.TextHyphenationCallback!("TYPOGRAPHY"));
        options.TextHyphenationCallback = shared.AsCallback();
        Assert.Equal(shared.GetBreakpoints("deterministic"), options.Clone().TextHyphenationCallback!("deterministic"));
    }

    [Fact]
    public void GeneratedText_UsesFirstPartyHyphenationDictionary() {
        var dictionary = new OfficeIMO.Drawing.OfficeTextHyphenationLexicon(new[] { "typog-ra-phy-mile-stone" });

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(118), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .TextHyphenationDictionary(dictionary)
            .Paragraph(paragraph => paragraph.AddText("typographymilestone"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        Assert.Contains("typographymile\u00AD", extracted, StringComparison.Ordinal);
        Assert.Contains("stone", extracted, StringComparison.Ordinal);
    }

    // The standard fonts draw a hyphen for U+00AD, but it shows only where a line ends at it.
    [Theory]
    [InlineData(118, "typography-milestone")]
    [InlineData(400, "typographymilestone")]
    public void OptionalHyphenIsDrawnOnlyAtTheEndOfALine(double pageWidth, string expected) {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(pageWidth), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                TextLineBreakCallback = token => new[] { token.IndexOf('\u00AD') + 1 }
            })
            .Paragraph(paragraph => paragraph.AddText("typography\u00ADmilestone")).ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(expected, string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Replace('\u00AD', '-'));
    }

    [Fact]
    public void PdfOptions_ClonePreservesTextHyphenationCallback() {
        OfficeIMO.Drawing.OfficeTextHyphenationCallback callback = token => token == "typographymilestone"
            ? new[] { 10 }
            : Array.Empty<int>();

        PdfCreateOptions options = new PdfCreateOptions().TextHyphenation(callback);

        PdfCreateOptions clone = options.Clone();

        Assert.Same(callback, clone.TextHyphenationCallback);
    }

    [Fact]
    public void GeneratedText_UsesTextHyphenationCallbackForLongUnspacedTokens() {
        int callbackCalls = 0;
        OfficeIMO.Drawing.OfficeTextHyphenationCallback callback = token => {
            callbackCalls++;
            return token == "typographymilestone"
                ? new[] { 10 }
                : Array.Empty<int>();
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(118), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .TextHyphenation(callback)
            .Paragraph(paragraph => paragraph.AddText("typographymilestone"))
            .ToBytes();

        string raw = PdfTestContentText.JoinTextArrays(Encoding.ASCII.GetString(bytes));
        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(callbackCalls > 0);
        Assert.Contains("7479706F6772617068792D", raw, StringComparison.Ordinal);
        Assert.Contains("6D696C6573746F6E65", raw, StringComparison.Ordinal);
        Assert.Contains("typography\u00AD", extracted, StringComparison.Ordinal);
        Assert.Contains("milestone", extracted, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedText_RollsBackPartialHyphenationWhenLaterChunkCannotFit() {
        OfficeIMO.Drawing.OfficeTextHyphenationCallback callback = token => token == "typographymilestone"
            ? new[] { 1 }
            : Array.Empty<int>();

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(118), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .TextHyphenation(callback)
            .Paragraph(paragraph => paragraph.AddText("typographymilestone"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.DoesNotContain("t-", extracted, StringComparison.Ordinal);
        Assert.Equal(1, CountOccurrences(extracted, "typography"));
    }

    [Fact]
    public void GeneratedText_BreaksLongDelimitedTokensAtRealDelimitersBeforeCharacterChunks() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(118), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Paragraph(paragraph => paragraph.AddText("CASE-REVIEW-LINE-001"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Contains("CASE-REVIEW-", extracted, StringComparison.Ordinal);
        Assert.Contains("LINE-001", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("CASE-REVIEW-LI", extracted, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedText_PreservesDelimiterChunksWhenLaterSegmentNeedsCharacterWrapping() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Paragraph(paragraph => paragraph.AddText("INV-DNS-LOCATOR-001"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        string[] lines = extracted
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains("INV-", lines);
        Assert.Contains("DNS-", lines);
        Assert.Contains("001", lines);
        Assert.DoesNotContain("INV-D", lines);
        Assert.DoesNotContain("NS-LO", lines);
        // The oversized LOCATOR- chunk wraps by characters at a metric-dependent position.
        Assert.Equal("INV-DNS-LOCATOR-001", string.Concat(lines));
        Assert.True(lines.Length >= 5);
    }

    [Fact]
    public void GeneratedText_UsesAvailableWidthAfterIdentifierDelimiters() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(160), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
                CompressContentStreams = false
            })
            .Paragraph(paragraph => paragraph.AddText(@"ACME\Service_2026AlphaIdentifier"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        string[] lines = extracted
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains(lines, line => line.StartsWith(@"ACME\Service_2026", StringComparison.Ordinal));
        Assert.DoesNotContain(@"ACME\Service_", lines);
    }

    [Fact]
    public void GeneratedText_CarriesDelimiterToNextLineBeforeSplittingWordSegment() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(86), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Paragraph(paragraph => paragraph.AddText("CASE-RECORD-STATIC-001"))
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        string[] lines = extracted
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains("CASE-", lines);
        Assert.Contains("RECORD", lines);
        Assert.Contains("-STATIC-", lines);
        Assert.Contains("001", lines);
        Assert.DoesNotContain("RECOR", lines);
        Assert.DoesNotContain("D-", lines);
    }

    [Fact]
    public void GeneratedTableText_CarriesDelimitedWordSegmentBeforeCharacterFallback() {
        var style = PdfTableStyles.Minimal();
        using var metric = PdfPigDocument.Open(PdfDocument.Create(new PdfCreateOptions {
                DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
            }).Paragraph(paragraph => paragraph.AddText("RECORD")).ToBytes());
        var measured = metric.GetPage(1).Letters;
        double wordAdvance = measured[measured.Count - 1].EndBaseLine.X - measured[0].StartBaseLine.X;
        // Keep the delimiter-carry case within a real cell frame. The former
        // 42-point column left only 34 points for a roughly 39-point word.
        double columnWidth = wordAdvance + style.EffectiveCellPaddingLeft * 2D;
        style.ColumnWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(columnWidth), global::OfficeIMO.OfficeLength.Points(70) };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(160), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(18), Right = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9),
                CompressContentStreams = false
            })
            .Table(new[] {
                new[] { "Code", "Summary" },
                new[] { "DNS-RECORD-STATIC-001", "Contract clause inventory" }
            }, style: style)
            .ToBytes();

        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        string[] lines = extracted
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains("RECORD", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain(lines, line => string.Equals(line, "RECOR", StringComparison.Ordinal));
        Assert.DoesNotContain(lines, line => string.Equals(line, "D-", StringComparison.Ordinal));
        using var rendered = PdfPigDocument.Open(bytes);
        var codeColumn = rendered.GetPage(1).Letters.Where(letter => letter.StartBaseLine.X < 18D + columnWidth).ToArray();
        Assert.Equal("CodeDNS-RECORD-STATIC-001", string.Concat(codeColumn.Select(letter => letter.Value)));
        Assert.All(codeColumn, letter => Assert.True(letter.EndBaseLine.X <= 18D + columnWidth - style.EffectiveCellPaddingLeft + .001D));
    }

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        int index = 0;
        while ((index = text.IndexOf(value, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += value.Length;
        }

        return count;
    }
}
