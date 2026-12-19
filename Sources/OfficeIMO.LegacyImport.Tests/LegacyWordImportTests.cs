using OfficeIMO.Legacy;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;
using OfficeIMO.Word;
using OfficeIMO.Word.Legacy;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.OpenDocument;

namespace OfficeIMO.LegacyImport.Tests;

public sealed class LegacyWordImportTests {
    public static IEnumerable<object[]> Families() {
        yield return new object[] { LegacyFixtureFactory.WordPerfect(), "archive.wpd", WordProcessorFormat.WordPerfect };
        yield return new object[] { LegacyFixtureFactory.WordStar(), "archive.ws4", WordProcessorFormat.WordStar };
        yield return new object[] { LegacyFixtureFactory.AmiPro(), "archive.sam", WordProcessorFormat.AmiPro };
        yield return new object[] { LegacyFixtureFactory.WordPro(), "archive.lwp", WordProcessorFormat.LotusWordPro };
        yield return new object[] { LegacyFixtureFactory.WorksWord(), "archive.wps", WordProcessorFormat.MicrosoftWorks };
        yield return new object[] { LegacyFixtureFactory.Write(true), "archive.wri", WordProcessorFormat.MicrosoftWrite };
        yield return new object[] { LegacyFixtureFactory.Write(false), "archive.doc", WordProcessorFormat.WordForDos };
    }

    [Theory]
    [MemberData(nameof(Families))]
    public void DetectsAndImportsEveryBoundedFamily(byte[] source, string sourceName, WordProcessorFormat expected) {
        using WordProcessorImportResult result = WordProcessorImporter.Import(source, new WordProcessorImportOptions { SourceName = sourceName });
        Assert.Equal(expected, result.Detection.Format);
        Assert.NotEmpty(result.PlainText);
        Assert.True(result.Report.RecoveredItemCount > 0);
        Assert.NotNull(result.Value);
    }

    [Fact]
    public void ImportedWordModelUsesEverySupportedModernOutputOwner() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(LegacyFixtureFactory.WordStar(), new WordProcessorImportOptions { SourceName = "archive.ws4" });
        Assert.Equal(LegacyImportQuality.Structured, imported.Report.Quality);
        Assert.Single(imported.Value.Lists);
        Assert.Contains(imported.Content.Paragraphs.SelectMany(paragraph => paragraph.Runs), run => run.Bold && run.Text == "paragraph");
        Assert.Contains(imported.Content.Paragraphs, paragraph => paragraph.PageBreakBefore && paragraph.IsList);
        Assert.Contains(imported.Content.Notes, note => note.Kind == WordProcessorNoteKind.Comment && note.Text.Contains("Recovered comment", StringComparison.Ordinal));
        using var docx = new MemoryStream();
        imported.Value.Save(docx);
        Assert.True(docx.Length > 100);
        Assert.Contains("First", imported.Value.ToHtml());
        Assert.Contains("paragraph", imported.Value.ToHtml());
        Assert.Contains("First", ((imported.Value.ToMarkdown().ToMarkdown())));
        Assert.Contains("paragraph", ((imported.Value.ToMarkdown().ToMarkdown())));
        Assert.StartsWith("%PDF", Encoding.ASCII.GetString((imported.Value.ToPdf()).ToBytes(), 0, 4));
        using var odt = new MemoryStream();
        imported.Value.ToOdt().Save(odt);
        Assert.True(odt.Length > 100);
    }

    [Fact]
    public void LimitsAndStructuredPolicyFailClosed() {
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("renamed plain text"),
            new WordProcessorImportOptions { SourceName = "renamed.wpd" }));
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(LegacyFixtureFactory.WordPerfect(), new WordProcessorImportOptions {
            SourceName = "archive.wpd", RequireStructured = true
        }));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(new byte[9], new WordProcessorImportOptions {
            FormatHint = WordProcessorFormat.WordStar, MaxInputBytes = 8
        }));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(LegacyFixtureFactory.WordStar(), new WordProcessorImportOptions {
            SourceName = "archive.ws4",
            Limits = new LegacyImportLimits { MaxTextCharacters = 8 }
        }));
    }

    [Fact]
    public void StructuredWordStarParagraphsEnforceTheRecordLimit() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("One\r\nTwo\r\n\x1A"),
            new WordProcessorImportOptions {
                FormatHint = WordProcessorFormat.WordStar,
                RequireStructured = true,
                Limits = new LegacyImportLimits { MaxRecords = 1, MaxItems = 100 }
            }));
    }

    [Fact]
    public void AmiProSam4RecoversStylesRunsAndParagraphLayout() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(LegacyFixtureFactory.AmiPro(), new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        Assert.Equal("4", imported.Metadata["AmiProVersion"]);
        Assert.Equal("1", imported.Metadata["StyleCount"]);
        WordProcessorStyleContent style = Assert.Single(imported.Content.Styles);
        Assert.Equal("Body Text", style.Name);
        Assert.Equal("Arial", style.FontFamily);
        Assert.Equal(12d, style.FontSize?.ToPoints());
        Assert.Equal(OfficeColor.Parse("FF0000"), style.Color);
        Assert.True(style.Bold);
        Assert.Equal(OfficeIMO.OfficeAlignment.Left, style.Alignment);
        Assert.Equal(12d, style.LineSpacing?.ToPoints());
        Assert.True(style.KeepWithNext);
        Assert.True(style.KeepLinesTogether);
        WordProcessorParagraphContent first = imported.Content.Paragraphs[0];
        Assert.Equal("Body Text", first.StyleName);
        Assert.Contains(first.Runs, run => run.Bold && run.Text == "bold");
        Assert.True(first.KeepWithNext);
        Assert.Equal(12d, first.LineSpacing?.ToPoints());
        Assert.Contains(imported.Content.Paragraphs, paragraph => paragraph.Alignment == OfficeIMO.OfficeAlignment.Center);

        DocumentFormat.OpenXml.Wordprocessing.Style projectedStyle = WordPackageXml.OpenSaved(imported.Value).MainDocumentPart!
            .StyleDefinitionsPart!.Styles!.Elements<DocumentFormat.OpenXml.Wordprocessing.Style>()
            .Single(candidate => candidate.StyleName?.Val?.Value == "Body Text");
        Assert.Equal("Arial", projectedStyle.StyleRunProperties!.RunFonts!.Ascii!.Value);
        Assert.Equal("24", projectedStyle.StyleRunProperties.FontSize!.Val!.Value);
        Assert.Equal("FF0000", projectedStyle.StyleRunProperties.Color!.Val!.Value);
        Assert.True(projectedStyle.StyleRunProperties.Bold!.Val!.Value);
        Assert.False(projectedStyle.StyleRunProperties.Italic!.Val!.Value);
        Assert.Equal(DocumentFormat.OpenXml.Wordprocessing.JustificationValues.Left,
            projectedStyle.StyleParagraphProperties!.Justification!.Val!.Value);
        Assert.Equal("240", projectedStyle.StyleParagraphProperties.SpacingBetweenLines!.Line!.Value);
        Assert.Equal("0", projectedStyle.StyleParagraphProperties.SpacingBetweenLines.Before!.Value);
        Assert.Equal("0", projectedStyle.StyleParagraphProperties.SpacingBetweenLines.After!.Value);
        Assert.NotNull(projectedStyle.StyleParagraphProperties.KeepNext);
        Assert.NotNull(projectedStyle.StyleParagraphProperties.KeepLines);
    }

    [Fact]
    public void EmptyAmiProSam4ProjectsAnEmptyDocument() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Equal(LegacyImportQuality.Structured, imported.Report.Quality);
        Assert.Empty(imported.Content.Paragraphs);
        Assert.Equal(string.Empty, imported.PlainText);
        imported.Report.ThrowIfLoss();
        Assert.Single(imported.Value.Paragraphs);
    }

    [Fact]
    public void AmiProRetainsFormattingOnlyParagraphs() {
        foreach (string paragraphSource in new[] { "<+B>", "@Body Text@" }) {
            string source = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro());
            source = source.Substring(0, source.IndexOf("[edoc]", StringComparison.Ordinal)) +
                "[edoc]\n" + paragraphSource + "\n";

            using WordProcessorImportResult imported = WordProcessorImporter.Import(
                Encoding.ASCII.GetBytes(source),
                new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

            WordProcessorParagraphContent paragraph = Assert.Single(imported.Content.Paragraphs);
            Assert.Equal(string.Empty, paragraph.Text);
            Assert.True(paragraph.Alignment == OfficeAlignment.Center || paragraph.StyleName == "Body Text");
            Assert.Single(imported.Value.Paragraphs);
            imported.Report.ThrowIfLoss();
        }
    }

    [Fact]
    public void AmiProProjectsFormattingAcrossEveryMultilineRunSegment() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n<+!>First\nSecond<-!>\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        DocumentFormat.OpenXml.Wordprocessing.Body? body = WordPackageXml.OpenSaved(imported.Value).MainDocumentPart?
            .Document?.Body;
        Assert.NotNull(body);
        DocumentFormat.OpenXml.Wordprocessing.Run[] textRuns = body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()
            .Where(run => run.InnerText == "First" || run.InnerText == "Second")
            .ToArray();
        Assert.Equal(2, textRuns.Length);
        Assert.All(textRuns, run => Assert.NotNull(run.RunProperties?.Bold));
        Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Break>());
        imported.Report.ThrowIfLoss();

        using WordProcessorImportResult formattingOnly = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n<+!>\n<-!>\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        DocumentFormat.OpenXml.Wordprocessing.Body? formattingOnlyBody = WordPackageXml.OpenSaved(formattingOnly.Value)
            .MainDocumentPart?.Document?.Body;
        Assert.NotNull(formattingOnlyBody);
        Assert.Single(formattingOnlyBody!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Break>());
        formattingOnly.Report.ThrowIfLoss();
    }

    [Fact]
    public void WordStarEmptyNotesRemainExplicitLoss() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStarWithEmptyNotes(),
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

        Assert.Empty(imported.Content.Notes);
        Assert.Equal("4", imported.Metadata["WordStarEmptyNoteCount"]);
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-note-empty-omitted");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProRejectsUnsafeDecodedEscapeCharacters() {
        foreach (string escaped in new[] { "<\\\t>", "</@>" }) {
            using WordProcessorImportResult imported = WordProcessorImporter.Import(
                Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n" + escaped + "Visible\n"),
                new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

            Assert.Equal("Visible", imported.PlainText);
            Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-inline-tag-malformed");
            Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
            using var docx = new MemoryStream();
            imported.Value.Save(docx);
            Assert.True(docx.Length > 0);
        }
    }

    [Fact]
    public void AmiProProjectionWritesExplicitOverridesForStyleResets() {
        string source = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro())
            .Replace("\n16385\n", "\n16391\n", StringComparison.Ordinal)
            .Replace("<+!>bold<-!> paragraph", "<+!>bold<-!><-\"><-#><:f> reset", StringComparison.Ordinal)
            .Replace("\n\n<+B>- Ami list\n", "\n", StringComparison.Ordinal);

        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(source),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        WordDocument document = Assert.IsType<WordDocument>(imported.Value);
        DocumentFormat.OpenXml.Wordprocessing.Run resetRun = WordPackageXml.OpenSaved(document)
            .MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()
            .Single(run => run.InnerText == " reset");
        DocumentFormat.OpenXml.Wordprocessing.RunProperties properties = resetRun.RunProperties!;
        Assert.False(properties.Bold!.Val!.Value);
        Assert.False(properties.Italic!.Val!.Value);
        Assert.Equal(DocumentFormat.OpenXml.Wordprocessing.UnderlineValues.None, properties.Underline!.Val!.Value);
        Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, properties.RunFonts!.Ascii!.Value);
        Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, properties.RunFonts.HighAnsi!.Value);
        Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, properties.RunFonts.EastAsia!.Value);
        Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, properties.RunFonts.ComplexScript!.Value);
        Assert.Equal(OfficeTheme.Default.TypeScale.Body.ToHalfPoints().ToString(System.Globalization.CultureInfo.InvariantCulture),
            properties.FontSize!.Val!.Value);
        Assert.Equal("auto", properties.Color!.Val!.Value);
        imported.Report.ThrowIfLoss();
    }

    [Fact]
    public void AmiProDocumentDirectivesRemainExplicitLoss() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n>directive payload\nVisible\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Equal("Visible", imported.PlainText);
        Assert.Equal("1", imported.Metadata["AmiProDocumentDirectiveCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-document-directive-unsupported");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProUnsupportedStyleFlagsRemainExplicitLoss() {
        string source = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro())
            .Replace("\n16385\n", "\n16513\n", StringComparison.Ordinal)
            .Replace("[algn]\n1\n", "[algn]\n17\n", StringComparison.Ordinal)
            .Replace("[spc]\n1\n", "[spc]\n17\n", StringComparison.Ordinal)
            .Replace("[brk]\n16\n", "[brk]\n18\n", StringComparison.Ordinal);
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(source),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Equal("0x80", imported.Metadata["AmiProUnsupportedStyleFlags.Formatting"]);
        Assert.Equal("0x10", imported.Metadata["AmiProUnsupportedStyleFlags.Alignment"]);
        Assert.Equal("0x10", imported.Metadata["AmiProUnsupportedStyleFlags.Spacing"]);
        Assert.Equal("0x2", imported.Metadata["AmiProUnsupportedStyleFlags.Break"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-style-flags-unsupported");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProConflictingStyleFlagsRemainExplicitLoss() {
        string fixture = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro());
        var conflicts = new[] {
            (Source: "\n16385\n", Replacement: "\n16397\n"),
            (Source: "[algn]\n1\n", Replacement: "[algn]\n3\n"),
            (Source: "[spc]\n1\n", Replacement: "[spc]\n3\n")
        };

        foreach ((string source, string replacement) in conflicts) {
            string malformed = fixture.Replace(source, replacement, StringComparison.Ordinal);
            Assert.NotEqual(fixture, malformed);
            using WordProcessorImportResult imported = WordProcessorImporter.Import(
                Encoding.ASCII.GetBytes(malformed),
                new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

            Assert.Empty(imported.Content.Styles);
            Assert.Equal("1", imported.Metadata["AmiProMalformedStyleBlockCount"]);
            Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-style-block-malformed");
            Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
        }
    }

    [Fact]
    public void WordStarPreservesRepeatedAndTrailingPageBreaks() {
        byte[] source = new byte[] { 0x02, 0x02 }
            .Concat(Encoding.ASCII.GetBytes("First\r\n"))
            .Concat(new byte[] { 0x0C, 0x0C })
            .Concat(Encoding.ASCII.GetBytes("Second\r\n"))
            .Concat(new byte[] { 0x0C, 0x1A })
            .ToArray();
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

        Assert.Equal(3, imported.Content.Paragraphs.Count(paragraph => paragraph.PageBreakBefore));
        Assert.True(imported.Content.Paragraphs[^1].PageBreakBefore);
        imported.Report.ThrowIfLoss();
    }

    [Fact]
    public void AmiProStyleMetadataAndInlineReferencesShareTheTextBudget() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.AmiPro(),
            new WordProcessorImportOptions {
                SourceName = "archive.sam",
                Limits = new LegacyImportLimits { MaxTextCharacters = 13 }
            }));

        byte[] inlineReference = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n@S@X\n");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(
            inlineReference,
            new WordProcessorImportOptions {
                SourceName = "archive.sam",
                Limits = new LegacyImportLimits { MaxTextCharacters = 1 }
            }));
    }

    [Fact]
    public void AmiProMalformedStyleBlocksAndInlineValuesAreReportedAsLoss() {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[tag]\nBroken\n[edoc]\nText<:S+bad><:fbad>\n");
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-style-block-malformed");
        Assert.Single(imported.Report.Findings, finding => finding.Code == "amipro-inline-tag-malformed");
        Assert.Equal("1", imported.Metadata["AmiProMalformedStyleBlockCount"]);
        Assert.Equal("2", imported.Metadata["AmiProMalformedInlineTagCount"]);
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Theory]
    [InlineData("<:f0,Arial,0,0,0>")]
    [InlineData("<:f-20,Arial,0,0,0>")]
    [InlineData("<:f15,Arial,0,0,0>")]
    [InlineData("<:f240,Arial,999,0,0>")]
    [InlineData("<:S+0>")]
    [InlineData("<:S+-4>")]
    public void AmiProInlineMeasurementsRejectInvalidValuesWithoutPartialFormatting(string tag) {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n" + tag + "X\n");
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        WordProcessorParagraphContent paragraph = Assert.Single(imported.Content.Paragraphs);
        WordProcessorRunContent run = Assert.Single(paragraph.Runs);
        Assert.Null(run.FontSize);
        Assert.Null(run.FontFamily);
        Assert.Null(run.Color);
        Assert.Null(paragraph.LineSpacing);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-inline-tag-malformed");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Theory]
    [InlineData("Body Text\n0\n[fnt]", "Body Text\nbad\n[fnt]")]
    [InlineData("[fnt]\nArial\n240\n", "[fnt]\nArial\n15\n")]
    [InlineData("240\n255\n16385", "240\nbad\n16385")]
    [InlineData("255\n16385\n[algn]", "255\nbad\n[algn]")]
    [InlineData("[algn]\n1\n0\n0\n0\n0", "[algn]\nbad\n0\n0\n0\n0")]
    [InlineData("[algn]\n1\n0\n0\n0\n0", "[algn]\n1\nbad\n0\n0\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\nbad\n240\n0\n0\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\nbad\n0\n0\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\n240\nbad\n0\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\n240\n0\nbad\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\n240\n0\n0\nbad")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\n240\n0\n-1\n0")]
    [InlineData("[spc]\n1\n240\n0\n0\n0", "[spc]\n1\n240\n0\n0\n-1")]
    [InlineData("[brk]\n16\n[edoc]", "[brk]\nbad\n[edoc]")]
    public void AmiProMalformedStyleNumericFieldsRemainExplicitLoss(string sourceValue, string replacement) {
        string fixture = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro());
        string malformed = fixture.Replace(sourceValue, replacement, StringComparison.Ordinal);
        Assert.NotEqual(fixture, malformed);

        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(malformed),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Equal("1", imported.Metadata["AmiProMalformedStyleBlockCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-style-block-malformed");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProStyleBlocksRejectUnconsumedFields() {
        string fixture = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro());
        string malformed = fixture.Replace("[brk]\n16\n[edoc]", "[brk]\n16\nunconsumed\n[edoc]", StringComparison.Ordinal);

        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(malformed),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Empty(imported.Content.Styles);
        Assert.Equal("1", imported.Metadata["AmiProMalformedStyleBlockCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-style-block-malformed");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Theory]
    [InlineData("[ver]\n4\n[ver]\n4\n[edoc]\nOne\n")]
    [InlineData("[ver]\n4\n[edoc]\nOne\n[edoc]\nTwo\n")]
    public void AmiProRejectsDuplicateSingletonSections(string source) {
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(source),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true }));
    }

    [Fact]
    public void AmiProRejectsStyleSubSectionsOutsideStyleBlocks() {
        foreach (string section in new[] { "fnt", "algn", "spc", "brk" }) {
            Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
                Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nVisible\n[" + section + "]\nDiscarded\n"),
                new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true }));
        }
    }

    [Fact]
    public void WordStarPageBreakCommandRejectsTrailingOpcodeText() {
        foreach (string command in new[] { ".PAGE heading", ".PA unexpected-text" }) {
            using WordProcessorImportResult imported = WordProcessorImporter.Import(
                Encoding.ASCII.GetBytes("\u0002\u0002" + command + "\r\nVisible\r\n\x1A"),
                new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

            Assert.Equal("Visible", imported.PlainText);
            Assert.DoesNotContain(imported.Content.Paragraphs, paragraph => paragraph.PageBreakBefore);
            Assert.Contains(imported.Report.Findings, finding => finding.Code == "wordstar-dot-command");
            Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
        }
    }

    [Fact]
    public void AmiProUnterminatedInlineOpenersAreScannedLinearlyWithoutHidingLaterStyleReferences() {
        string text = string.Concat(Enumerable.Repeat("<x", 100_000));
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n" + text + "@Missing@End\n");

        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });

        Assert.Equal(text + "End", imported.PlainText);
    }

    [Fact]
    public void AmiProDuplicateStyleDefinitionsCannotDisappearFromNoLossClaims() {
        string fixture = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro());
        int styleStart = fixture.IndexOf("[tag]", StringComparison.Ordinal);
        int documentStart = fixture.IndexOf("[edoc]", StringComparison.Ordinal);
        string duplicate = fixture.Substring(styleStart, documentStart - styleStart);
        byte[] source = Encoding.ASCII.GetBytes(fixture.Insert(documentStart, duplicate));

        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        Assert.Equal("1", imported.Metadata["AmiProDuplicateStyleCount"]);
        Assert.Single(imported.Report.Findings, finding => finding.Code == "amipro-style-duplicate");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProInlineFontFieldsAreParsedWithBoundedCardinality() {
        string source = "[ver]\n4\n[edoc]\n<:f" + new string(',', 100_000) + ">Visible\n";
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(source),
            new WordProcessorImportOptions {
                SourceName = "archive.sam",
                RequireStructured = true,
                Limits = new LegacyImportLimits { MaxTextCharacters = 200_000 }
            });

        Assert.Equal("Visible", imported.PlainText);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "amipro-inline-tag-malformed");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void AmiProPreservesHalfPointStyleAndInlineFontSizes() {
        string styledSource = Encoding.ASCII.GetString(LegacyFixtureFactory.AmiPro())
            .Replace("[fnt]\nArial\n240\n", "[fnt]\nArial\n210\n", StringComparison.Ordinal);
        using WordProcessorImportResult styled = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(styledSource),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        Assert.Equal(10.5d, styled.Content.Paragraphs[0].Runs[0].FontSize?.ToPoints());

        byte[] inlineSource = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n<:f210,Arial,0,0,0>X\n");
        using WordProcessorImportResult inline = WordProcessorImporter.Import(
            inlineSource,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        Assert.Equal(10.5d, inline.Content.Paragraphs[0].Runs[0].FontSize?.ToPoints());
    }

    [Fact]
    public void AmiProStructuredProfileRejectsUndeclaredExtendedTextEncoding() {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nX\n");
        source[Array.IndexOf(source, (byte)'X')] = 0xE9;
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam" }));
    }

    [Theory]
    [InlineData((byte)0x00)]
    [InlineData((byte)0x01)]
    [InlineData((byte)0x0B)]
    [InlineData((byte)0x0C)]
    public void AmiProStructuredProfileRejectsXmlInvalidAsciiControls(byte control) {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nXY\n");
        source[Array.IndexOf(source, (byte)'Y')] = control;

        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true }));
    }

    [Fact]
    public void AmiProParsingHonorsCancellationAfterInputValidation() {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n<+!><-!>X\n");
        using var cancellation = new CancellationTokenSource();
        var parser = new AmiProSamParser(source, new LegacyImportLimits(), cancellation.Token);
        cancellation.Cancel();

        OperationCanceledException error = Assert.Throws<OperationCanceledException>(() => parser.Parse());
        Assert.Equal(cancellation.Token, error.CancellationToken);
    }

    [Fact]
    public void CompoundDetectionHonorsRaisedDirectoryEntryLimit() {
        byte[] source = LegacyFixtureFactory.CompoundWithLargeDirectory();
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => WordProcessorImporter.Detect(
            source,
            new WordProcessorImportOptions { SourceName = "archive.lwp" }));
        Assert.Equal("legacy-import", error.Owner);
        Assert.Equal(nameof(LegacyImportLimits.MaxCompoundStreams), error.LimitName);
        Assert.Equal(512L, error.Limit);

        WordProcessorDetection detected = WordProcessorImporter.Detect(
            source,
            new WordProcessorImportOptions {
                SourceName = "archive.lwp",
                Limits = new LegacyImportLimits { MaxCompoundStreams = 17 * 32 }
            });

        Assert.Equal(WordProcessorFormat.LotusWordPro, detected.Format);
    }

    [Fact]
    public void WordStarDetectionRequiresCoherentGrammarAndHintedWeakInputIsSalvage() {
        byte[] arbitraryHighBit = Enumerable.Repeat((byte)0xC1, 128).ToArray();
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Detect(arbitraryHighBit, new WordProcessorImportOptions { SourceName = "random.ws4" }));

        using WordProcessorImportResult hinted = WordProcessorImporter.Import(arbitraryHighBit, new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar });
        Assert.Equal(LegacyImportQuality.Salvage, hinted.Report.Quality);
        Assert.Equal("wordstar-family-salvage", hinted.Report.SourceFormatId);
    }

    [Theory]
    [InlineData((byte)0x0D)]
    [InlineData((byte)0x0A)]
    public void WordStarAdmissionAcceptsEveryStructuredHardParagraphTerminator(byte terminator) {
        byte[] source = new byte[] { 0x02, 0x02 }
            .Concat(Encoding.ASCII.GetBytes("One"))
            .Append(terminator)
            .Concat(Encoding.ASCII.GetBytes("Two"))
            .Append(terminator)
            .Append((byte)0x1A)
            .ToArray();

        WordProcessorDetection detected = WordProcessorImporter.Detect(source);
        Assert.Equal(WordProcessorFormat.WordStar, detected.Format);
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { RequireStructured = true });
        Assert.Equal(new[] { "One", "Two" }, imported.Content.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void WorksShortHeaderRequiresCorroboratingSourceEvidence() {
        byte[] source = LegacyFixtureFactory.WorksWord();
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Detect(source));
        Assert.Equal(WordProcessorFormat.MicrosoftWorks,
            WordProcessorImporter.Detect(source, new WordProcessorImportOptions { SourceName = "archive.wps" }).Format);
    }

    [Fact]
    public void WordStarPreservesExplicitEmptyParagraphsAndBoundsFormattedRuns() {
        byte[] paragraphs = Encoding.ASCII.GetBytes("\u0002\u0002One\r\n\r\nThree\r\n\u001A");
        using WordProcessorImportResult imported = WordProcessorImporter.Import(paragraphs, new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });
        Assert.Equal(3, imported.Content.Paragraphs.Count);
        Assert.Equal(string.Empty, imported.Content.Paragraphs[1].Text);

        var alternating = new List<byte>();
        for (int index = 0; index < 20; index++) { alternating.Add((byte)'A'); alternating.Add(0x02); }
        alternating.AddRange(new byte[] { 0x0D, 0x0A, 0x1A });
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(alternating.ToArray(), new WordProcessorImportOptions {
            FormatHint = WordProcessorFormat.WordStar,
            Limits = new LegacyImportLimits { MaxItems = 8 }
        }));

        var large = new List<byte>(300_010) { 0x02, 0x02 };
        large.AddRange(Enumerable.Repeat((byte)'A', 300_000));
        large.AddRange(new byte[] { 0x0D, 0x0A, 0x1A });
        using WordProcessorImportResult largeImported = WordProcessorImporter.Import(large.ToArray(), new WordProcessorImportOptions { SourceName = "large.ws7", RequireStructured = true });
        Assert.Equal(LegacyImportQuality.Structured, largeImported.Report.Quality);
    }

    [Fact]
    public void WordStarParagraphStyleSequencesAttachToFollowingParagraphs() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStarWithStyles(),
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

        Assert.Collection(imported.Content.Paragraphs,
            paragraph => {
                Assert.Equal("Body paragraph", paragraph.Text);
                Assert.Equal("Body", paragraph.StyleName);
            },
            paragraph => {
                Assert.Equal("Heading paragraph", paragraph.Text);
                Assert.Equal("Heading", paragraph.StyleName);
            });

        WordParagraphInfo[] projected = imported.Value.Inspect().Sections
            .SelectMany(section => section.Elements)
            .OfType<WordParagraphInfo>()
            .ToArray();
        Assert.Collection(projected,
            paragraph => {
                Assert.Equal("Body paragraph", paragraph.Text);
                Assert.Equal("Body", paragraph.StyleName);
            },
            paragraph => {
                Assert.Equal("Heading paragraph", paragraph.Text);
                Assert.Equal("Heading", paragraph.StyleName);
            });
    }

    [Fact]
    public void WordStarStyleSequenceTextCannotExceedTheSharedCharacterBudget() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStarWithStyle(new string('S', 32)),
            new WordProcessorImportOptions {
                FormatHint = WordProcessorFormat.WordStar,
                Limits = new LegacyImportLimits { MaxTextCharacters = 16 }
            }));
    }

    [Fact]
    public void WordStarCoalescesUnknownDotCommandsAndPlainTextRemainsHardBounded() {
        byte[] commands = Encoding.ASCII.GetBytes("\u0002\u0002.XX first\r\n.YY second\r\nText\r\n\u001A");
        using WordProcessorImportResult imported = WordProcessorImporter.Import(commands, new WordProcessorImportOptions {
            FormatHint = WordProcessorFormat.WordStar,
            RequireStructured = true
        });
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-dot-command");
        Assert.Equal("2", imported.Metadata["WordStarUnknownDotCommandCount"]);

        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("A\r\nB\r\n\u001A"),
            new WordProcessorImportOptions {
                FormatHint = WordProcessorFormat.WordStar,
                Limits = new LegacyImportLimits { MaxTextCharacters = 2 }
            }));
    }

    [Fact]
    public void WordStarUnsupportedControlsAndMetadataOnlyHeadersAreReportedAsLoss() {
        byte[] source = Encoding.ASCII.GetBytes("\u0002\u0002.HE Header\r\n.FO Footer\r\nBody").Concat(new byte[] { 0x07, 0x0D, 0x0A, 0x1A }).ToArray();
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

        Assert.Equal("Header", imported.Metadata["Header"]);
        Assert.Equal("Footer", imported.Metadata["Footer"]);
        Assert.Equal("2", imported.Metadata["WordStarHeaderFooterMetadataOnlyCount"]);
        Assert.Equal("1", imported.Metadata["WordStarUnsupportedControl.0x07Count"]);
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-header-footer-metadata-only");
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-control-unsupported");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void WordStarRejectsNonPaddingDataAfterEof() {
        byte[] source = Encoding.ASCII.GetBytes("\u0002\u0002Text\r\n\u001ATrailing");
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            source,
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar }));
    }

    [Fact]
    public void WordStarCoalescesRepeatedSequenceResourceAndListDiagnostics() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStarWithRepeatedDiagnostics(),
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true });

        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-sequence-partial");
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-sequence-unsupported");
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-graphics-reference-inert");
        Assert.Single(imported.Report.Findings, finding => finding.Code == "wordstar-list-inferred");
        Assert.Equal("3", imported.Metadata["WordStarPartialSequence.0x00Count"]);
        Assert.Equal("3", imported.Metadata["WordStarUnsupportedSequence.0x20Count"]);
        Assert.Equal("3", imported.Metadata["WordStarGraphicsReferenceCount"]);
        Assert.Equal("2", imported.Metadata["WordStarInferredListCount"]);
    }

    [Fact]
    public void AmiProUnsupportedVersionsSalvageAndAllObjectSectionsAreInventoried() {
        byte[] version3 = Encoding.ASCII.GetBytes("[ver]\n3\n[edoc]\nLegacy Ami text\n");
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Detect(version3, new WordProcessorImportOptions { SourceName = "archive.sam" }));
        using WordProcessorImportResult salvage = WordProcessorImporter.Import(version3, new WordProcessorImportOptions { FormatHint = WordProcessorFormat.AmiPro });
        Assert.Equal(LegacyImportQuality.Salvage, salvage.Report.Quality);
        Assert.Equal("ami-pro-sam-unsupported-salvage", salvage.Report.SourceFormatId);

        byte[] sections = Encoding.ASCII.GetBytes("[ver]\n4\n[frm]\nframe payload\n[edoc]\nText\n[objdata]\nobject payload\n[lay]\nlayout payload\n");
        using WordProcessorImportResult structured = WordProcessorImporter.Import(sections, new WordProcessorImportOptions { SourceName = "archive.sam" });
        Assert.True(structured.Report.InertContent.HasFlag(LegacyInertContentKinds.EmbeddedObjects));
        Assert.Contains(structured.Report.Findings, finding => finding.Code == "amipro-embedded-object-inert");
        Assert.Contains(structured.Report.Findings, finding => finding.Code == "amipro-section-unsupported");
    }

    [Fact]
    public void AmiProIndentedSectionBoundariesRemainInert() {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nVisible text\n  [objdata]  \nobject payload\n");
        using WordProcessorImportResult imported = WordProcessorImporter.Import(source, new WordProcessorImportOptions {
            SourceName = "archive.sam",
            RequireStructured = true
        });

        Assert.Equal("Visible text", imported.PlainText);
        Assert.DoesNotContain("objdata", imported.PlainText, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("object payload", imported.PlainText, StringComparison.OrdinalIgnoreCase);
        Assert.True(imported.Report.InertContent.HasFlag(LegacyInertContentKinds.EmbeddedObjects));
    }

    [Fact]
    public void SalvageWordParsingEnforcesTheRecordLimit() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.WordPerfect(),
            new WordProcessorImportOptions {
                FormatHint = WordProcessorFormat.WordPerfect,
                Limits = new LegacyImportLimits { MaxRecords = 1, MaxItems = 100 }
            }));
    }

    [Fact]
    public void AmiProVersionMarkerMustStartTheHeader() {
        byte[] prefixed = Encoding.ASCII.GetBytes("unrelated data\n[ver]\n4\n[edoc]\nText\n");
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Detect(
            prefixed,
            new WordProcessorImportOptions { SourceName = "archive.sam" }));

        using WordProcessorImportResult whitespace = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes(" \t\n[ver]\n4\n[edoc]\nText\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", RequireStructured = true });
        Assert.Equal(LegacyImportQuality.Structured, whitespace.Report.Quality);
    }

    [Fact]
    public void AmiProRecordLimitIsCheckedBeforeLineMaterialization() {
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nOne\nTwo\nThree\n");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(source, new WordProcessorImportOptions {
            SourceName = "archive.sam",
            Limits = new LegacyImportLimits { MaxRecords = 4 }
        }));
    }

    [Fact]
    public void AmiProFormattedRunsAndUnknownTagKindsRespectItemLimit() {
        var source = new StringBuilder("[ver]\n4\n[edoc]\n");
        for (int index = 0; index < 20; index++) source.Append("A<+!>B<-!>");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(Encoding.ASCII.GetBytes(source.ToString()), new WordProcessorImportOptions {
            SourceName = "archive.sam",
            Limits = new LegacyImportLimits { MaxItems = 8 }
        }));

        source.Clear().Append("[ver]\n4\n[edoc]\nText");
        for (int index = 0; index < 20; index++) source.Append('<').Append("unknown").Append(index).Append('>');
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordProcessorImporter.Import(Encoding.ASCII.GetBytes(source.ToString()), new WordProcessorImportOptions {
            SourceName = "archive.sam",
            Limits = new LegacyImportLimits { MaxItems = 8 }
        }));

        string overlongSection = "[" + new string('A', 16_384) + "]";
        using WordProcessorImportResult boundedDiagnostic = WordProcessorImporter.Import(
            Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\nText\n" + overlongSection + "\npayload\n"),
            new WordProcessorImportOptions { SourceName = "archive.sam", Limits = new LegacyImportLimits { MaxTextCharacters = 16 } });
        Assert.Contains(boundedDiagnostic.Report.Findings, finding => finding.Code == "amipro-section-unsupported" && finding.Message.Length < 256);
    }

    [Fact]
    public void WordStarExternalGraphicsStayInertAndMalformedSequencesFailClosed() {
        using WordProcessorImportResult imported = WordProcessorImporter.Import(LegacyFixtureFactory.WordStarWithGraphics(), new WordProcessorImportOptions { SourceName = "archive.ws7", FormatHint = WordProcessorFormat.WordStar });
        WordProcessorResourceReference resource = Assert.Single(imported.Content.Resources);
        Assert.Equal("Graphics", resource.Kind);
        Assert.EndsWith("FIGURE.PCX", resource.Reference, StringComparison.Ordinal);
        Assert.True(imported.Report.InertContent.HasFlag(LegacyInertContentKinds.ExternalLinks));

        byte[] malformed = { (byte)'T', 0x1D, 0x20, 0, 0x06, (byte)'X', 0x1A };
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(malformed, new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar }));
    }

    [Theory]
    [InlineData((byte)0x03)]
    [InlineData((byte)0x04)]
    [InlineData((byte)0x05)]
    [InlineData((byte)0x06)]
    [InlineData((byte)0x10)]
    [InlineData((byte)0x11)]
    public void WordStarTextBearingSequencesRejectUnsupportedControls(byte sequenceType) {
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStarSequenceWithControl(sequenceType, 0x07),
            new WordProcessorImportOptions { FormatHint = WordProcessorFormat.WordStar, RequireStructured = true }));
    }

    [Fact]
    public void ImportHonorsCancellation() {
        Assert.Throws<OperationCanceledException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.WordStar(),
            new WordProcessorImportOptions { SourceName = "archive.ws4" },
            new CancellationToken(canceled: true)));
    }

    [Fact]
    public void ReaderHandlerProjectsLegacyWarningsAndContent() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacyWordHandler().Build();
        using var stream = new MemoryStream(LegacyFixtureFactory.WordPerfect());
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "archive.wpd");
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Recovered WordPerfect", StringComparison.Ordinal));
        Assert.Contains(OfficeDocumentReaderBuilderWordExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()), warning => warning.Contains("Legacy import quality", StringComparison.Ordinal));
    }

    [Fact]
    public void ReaderHandlerPreservesLegacyWarningsWhenProjectionHasNoChunks() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacyWordHandler().Build();
        byte[] source = Encoding.ASCII.GetBytes("[ver]\n4\n[edoc]\n>unsupported directive\n");

        OfficeDocumentReadResult result = reader.ReadDocument(source, "archive.sam");

        Assert.Empty(result.Chunks);
        Assert.Contains(OfficeDocumentReaderBuilderWordExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("Legacy import quality", StringComparison.Ordinal));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("amipro-document-directive-unsupported", StringComparison.Ordinal));
    }

    [Fact]
    public void AmiProRemainsOnLegacyWordHandlerInPreferContentMode() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers()
            .Build();

        OfficeDocumentReadResult result = reader.ReadDocument(
            LegacyFixtureFactory.AmiPro(),
            "archive.sam",
            new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });

        Assert.Contains(OfficeDocumentReaderBuilderWordExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Ami Pro", StringComparison.Ordinal));
    }

    [Fact]
    public void WordStarRemainsOnLegacyWordHandlerInPreferContentMode() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers()
            .Build();

        OfficeDocumentReadResult result = reader.ReadDocument(
            LegacyFixtureFactory.WordStarMarkdownLike(),
            "archive.ws4",
            new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });

        Assert.Contains(OfficeDocumentReaderBuilderWordExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("WordStar heading", StringComparison.Ordinal));
    }

    [Fact]
    public void WordReaderContentRoutesStrongDosDocHeadersWithoutStealingCompoundDoc() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers()
            .Build();
        using var stream = new MemoryStream(LegacyFixtureFactory.Write(write: false));

        OfficeDocumentReadResult result = reader.ReadDocument(stream, "archive.doc");

        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Word DOS recovered paragraph", StringComparison.Ordinal));
        Assert.Contains(OfficeDocumentReaderBuilderWordExtensions.LegacyHandlerId, result.CapabilitiesUsed);
    }

    [Fact]
    public void NormalWordHandlerDoesNotOptIntoWordForDosSalvage() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        Assert.ThrowsAny<Exception>(() => reader.ReadDocument(
            LegacyFixtureFactory.Write(false),
            "archive.doc"));
    }

    [Fact]
    public void CoordinatedWordRegistrationAppliesLegacyOptionsToDosDocRouting() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                RequireStructured = true
            } })
            .Build();
        using var stream = new MemoryStream(LegacyFixtureFactory.Write(write: false));

        Assert.Throws<InvalidDataException>(() => reader.ReadDocument(stream, "archive.doc"));
    }

    [Fact]
    public void CoordinatedWordRegistrationBoundsNonSeekableDosRoutingBeforeSnapshot() {
        byte[] source = LegacyFixtureFactory.Write(write: false);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                MaxInputBytes = 128
            } })
            .Build();
        using var stream = new NonSeekableStream(source);

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(stream, "archive.doc"));
        Assert.Contains("MaxInputBytes", exception.Message, StringComparison.Ordinal);
        Assert.Equal(97, stream.RequestedCounts[0]);
        Assert.All(stream.RequestedCounts.Skip(1), count => Assert.InRange(count, 1, 32));
        Assert.Equal(129, stream.BytesRead);
    }

    [Fact]
    public async Task CoordinatedWordRegistrationBoundsNonSeekableDosRoutingBeforeAsyncSnapshot() {
        byte[] source = LegacyFixtureFactory.Write(write: false);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                MaxInputBytes = 128
            } })
            .Build();
        using var stream = new NonSeekableStream(source);

        OfficeIMO.OfficeLimitExceededException exception = await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocumentAsync(stream, "archive.doc"));
        Assert.Contains("MaxInputBytes", exception.Message, StringComparison.Ordinal);
        Assert.Equal(97, stream.RequestedCounts[0]);
        Assert.All(stream.RequestedCounts.Skip(1), count => Assert.InRange(count, 1, 32));
        Assert.Equal(129, stream.BytesRead);
    }

    [Fact]
    public void CoordinatedWordRegistrationDoesNotApplyDosLimitToModernDocContent() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(new string('M', 1_024));
        using var package = new MemoryStream();
        document.Save(package);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddWordAndLegacyHandlers(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                MaxInputBytes = 128
            } })
            .Build();
        package.Position = 0;

        OfficeDocumentReadResult result = reader.ReadDocument(package, "modern.doc");
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("MMM", StringComparison.Ordinal));
    }

    [Fact]
    public void ReaderLimitCannotRaiseConfiguredLegacyWordLimit() {
        byte[] source = LegacyFixtureFactory.WordPerfect();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacyWordHandler(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                MaxInputBytes = source.Length - 1
            } })
            .Build();

        using var stream = new MemoryStream(source);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(stream, "archive.wpd",
            new ReaderOptions { MaxInputBytes = source.Length + 100L }));
    }

    [Fact]
    public void LegacyWordHandlerUsesConfiguredLimitBeforeBufferingNonSeekableStreams() {
        byte[] source = LegacyFixtureFactory.WordPerfect().Concat(new byte[256 * 1024]).ToArray();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacyWordHandler(new ReaderWordOptions { LegacyImport = new WordProcessorImportOptions {
                MaxInputBytes = 128
            } })
            .Build();
        using var stream = new NonSeekableStream(source);

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => reader.ReadDocument(stream, "archive.wpd",
            new ReaderOptions { MaxInputBytes = source.Length + 100L }));
        Assert.True(stream.BytesRead < source.Length);
    }

    [Fact]
    public void CompoundFamiliesRequireAValidCompoundDirectory() {
        Assert.Throws<InvalidDataException>(() => WordProcessorImporter.Import(
            LegacyFixtureFactory.TruncatedCompoundHeader(),
            new WordProcessorImportOptions { SourceName = "archive.lwp" }));
    }

    [Fact]
    public void ReaderRegistrationCapturesLegacyImportOptions() {
        var options = new WordProcessorImportOptions {
            FormatHint = WordProcessorFormat.WordPerfect,
            MaxInputBytes = 1024
        };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacyWordHandler(new ReaderWordOptions { LegacyImport = options }).Build();
        options.FormatHint = WordProcessorFormat.AmiPro;
        options.MaxInputBytes = 1;

        using var stream = new MemoryStream(LegacyFixtureFactory.WordPerfect());
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "archive.wpd");
        Assert.Contains(result.Chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()),
            warning => warning.Contains("wordperfect-5-6", StringComparison.Ordinal));
    }

    private sealed class NonSeekableStream : Stream {
        private readonly MemoryStream _inner;

        internal NonSeekableStream(byte[] data) => _inner = new MemoryStream(data, writable: false);
        internal long BytesRead { get; private set; }
        internal List<int> RequestedCounts { get; } = new();
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) {
            RequestedCounts.Add(count);
            int read = _inner.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
        public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            RequestedCounts.Add(count);
            int read = await _inner.ReadAsync(buffer, offset, count, cancellationToken);
            BytesRead += read;
            return read;
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
