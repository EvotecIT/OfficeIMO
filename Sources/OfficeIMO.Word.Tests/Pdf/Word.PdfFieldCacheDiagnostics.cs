using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("complex-body", "body", true, " LISTNUM CustomHeadings \\l 5 ")]
    [InlineData("simple-body", "body", false, " LISTNUM CustomHeadings \\l 5 ")]
    [InlineData("simple-table", "table", false, " REF MissingBookmark ")]
    [InlineData("complex-header", "header", true, " DATE ")]
    [InlineData("simple-footer", "footer", false, " NUMWORDS ")]
    [InlineData("body-page-field", "body", true, " PAGE ")]
    public void SaveAsPdf_FieldCache_MissingDisplayResultReportsOmissionWithoutChangingSource(
        string caseId, string story, bool complex, string instruction) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = AddFieldCacheDiagnosticParagraph(document, story);
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("BEFORE"))));
        AppendDiagnosticField(paragraph, complex, instruction, cache: "missing");
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        string sourceXml = paragraph.Xml().OuterXml;

        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        var warning = Assert.Single(result.Warnings, item => item.Code == "native-field-result-unavailable");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.Equal(PdfConversionWarningSeverity.Warning, warning.Severity);
        Assert.True(result.HasLoss);
        Assert.False(result.Report.HasErrors);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("BEFOREAFTER", visible, StringComparison.Ordinal);
        Assert.DoesNotContain(instruction.Trim(), visible, StringComparison.Ordinal);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
        Assert.Empty(Assert.Single(document.InspectFields()).ResultText);
    }

    [Theory]
    [InlineData("complex-empty", true, "empty")]
    [InlineData("simple-empty", false, "empty")]
    [InlineData("simple-empty-run", false, "empty-run")]
    [InlineData("simple-wrapped-empty-run", false, "wrapped-empty-run")]
    [InlineData("complex-stored", true, "stored")]
    [InlineData("simple-stored", false, "stored")]
    public void SaveAsPdf_FieldCache_ExplicitEmptyAndStoredResultsDoNotReportMissingCache(
        string caseId, bool complex, string cache) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = document.AddParagraph("BEFORE");
        AppendDiagnosticField(paragraph, complex, " LISTNUM CustomHeadings \\l 5 ", cache);
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-field-result-unavailable");
        result.ThrowIfLoss();
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains(cache == "stored" ? "BEFORESTOREDRESULTAFTER" : "BEFOREAFTER", visible, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("bookmark")]
    [InlineData("proofing")]
    [InlineData("wrapped-bookmark")]
    public void SaveAsPdf_FieldCache_NonRenderingSimpleFieldChildrenStillReportMissingResult(string metadata) {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = document.AddParagraph("BEFORE");
        var field = new W.SimpleField { Instruction = " LISTNUM CustomHeadings \\l 5 " };
        switch (metadata) {
            case "bookmark":
                field.Append(new W.BookmarkStart { Id = "1", Name = "MissingFieldBookmark" }, new W.BookmarkEnd { Id = "1" });
                break;
            case "proofing":
                field.Append(new W.ProofError { Type = W.ProofingErrorValues.SpellStart },
                    new W.ProofError { Type = W.ProofingErrorValues.SpellEnd });
                break;
            case "wrapped-bookmark":
                field.Append(new W.Hyperlink(new W.BookmarkStart { Id = "1", Name = "MissingFieldBookmark" },
                    new W.BookmarkEnd { Id = "1" }));
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(metadata));
        }
        paragraph.Edit(p => p.Append(field, new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        string sourceXml = paragraph.Xml().OuterXml;

        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        var warning = Assert.Single(result.Warnings, item => item.Code == "native-field-result-unavailable");
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.Equal(PdfConversionWarningSeverity.Warning, warning.Severity);
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Contains("BEFOREAFTER", string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value)), StringComparison.Ordinal);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Theory]
    [InlineData("direct-hidden", "direct", false)]
    [InlineData("character-hidden", "character", false)]
    [InlineData("paragraph-hidden", "paragraph", false)]
    [InlineData("document-hidden", "document", false)]
    [InlineData("visible-override", "character", true)]
    public void SaveAsPdf_FieldCache_MissingResultDiagnosticUsesEffectiveVisibility(
        string caseId, string hiddenSource, bool visibleOverride) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        document.AddParagraph("BODY");
        WordPartXml.EditStyles(document, styles => {
            styles.Append(new W.Style(new W.StyleRunProperties(new W.Vanish())) {
                Type = hiddenSource == "paragraph" ? W.StyleValues.Paragraph : W.StyleValues.Character,
                StyleId = "HiddenMissingField"
            });
            if (hiddenSource == "document") styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!
                .AddChild(new W.Vanish(), true);
        });
        WordParagraph paragraph = document.AddParagraph();
        if (hiddenSource == "paragraph") paragraph.StyleId("HiddenMissingField");
        var properties = new W.RunProperties();
        if (hiddenSource == "direct") properties.AddChild(new W.Vanish(), true);
        if (hiddenSource == "character") properties.AddChild(new W.RunStyle { Val = "HiddenMissingField" }, true);
        if (visibleOverride) properties.AddChild(new W.Vanish { Val = false }, true);
        AppendDiagnosticField(paragraph, complex: true, " LISTNUM CustomHeadings \\l 5 ", "missing", properties);
        Assert.Empty(document.ValidateDocument());

        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.Equal(visibleOverride ? 1 : 0, result.Warnings.Count(item => item.Code == "native-field-result-unavailable"));
        if (visibleOverride) Assert.True(result.HasLoss);
        else result.ThrowIfLoss();
    }

    [Theory]
    [InlineData("set-variable", " SET Bookmark 1 ")]
    [InlineData("ask-input", " ASK Bookmark \"Question\" ")]
    [InlineData("toc-entry", " TC \"Entry\" ")]
    [InlineData("index-entry", " XE \"Entry\" ")]
    public void SaveAsPdf_FieldCache_NonDisplayFieldsDoNotRequireDisplayResult(string caseId, string instruction) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = document.AddParagraph("BEFORE");
        AppendDiagnosticField(paragraph, complex: true, instruction, "missing");
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-field-result-unavailable");
        result.ThrowIfLoss();
    }

    [Theory]
    [InlineData("simple-header", false, false)]
    [InlineData("complex-footer", true, true)]
    public void SaveAsPdf_FieldCache_CalculatedRunningCountersDoNotRequireStoredResults(string caseId, bool complex, bool footer) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        document.AddParagraph("BODY");
        WordParagraph paragraph = AddFieldCacheDiagnosticParagraph(document, footer ? "footer" : "header");
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("RUNNING"))));
        foreach (string instruction in new[] { " PAGE ", " NUMPAGES ", " SECTIONPAGES " }) {
            AppendDiagnosticField(paragraph, complex, instruction, "missing");
            paragraph.Edit(p => p.Append(new W.Run(new W.Text("END"))));
        }
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-field-result-unavailable");
        result.ThrowIfLoss();
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("RUNNING1END1END1END", visible, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_FieldCache_InactiveStoredRunningFieldDoesNotReportMissingCache() {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        document.PageSetup.DifferentFirstPage = true;
        _ = document.PageSetup.Header;
        WordHeader target = RequireSectionHeader(document, 0, W.HeaderFooterValues.First);
        WordParagraph paragraph = target.AddParagraph();
        AppendDiagnosticField(paragraph, complex: true, " LISTNUM CustomHeadings \\l 5 ", "missing");
        document.AddParagraph("BODY");
        WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.RemoveAllChildren<W.TitlePage>());
        Assert.Single(document.InspectFields());
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-field-result-unavailable");
        result.ThrowIfLoss();
    }

    [Fact]
    public void SaveAsPdf_FieldCache_InstructionNestedFieldDoesNotReportVisibleResultLoss() {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = document.AddParagraph("BEFORE");
        paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" QUOTE "))));
        AppendDiagnosticField(paragraph, complex: true, " LISTNUM CustomHeadings \\l 5 ", "missing");
        paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            new W.Run(new W.Text("STOREDRESULT")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }),
            new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-field-result-unavailable");
        result.ThrowIfLoss();
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        Assert.Contains("BEFORESTOREDRESULTAFTER", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)), StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_FieldCache_ReusedOptionsRebuildsInventoryAndKeepsEarlierReports() {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = document.AddParagraph("BEFORE");
        AppendDiagnosticField(paragraph, complex: true, " LISTNUM CustomHeadings \\l 5 ", "missing");
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("AFTER"))));
        WordPdfExportOptions options = FieldCacheDiagnosticOptions();
        var first = document.ConvertToPdfWithEvidence(options);
        var repeated = document.ConvertToPdfWithEvidence(options);
        Assert.Single(first.Warnings, item => item.Code == "native-field-result-unavailable");
        Assert.Single(repeated.Warnings, item => item.Code == "native-field-result-unavailable");

        paragraph.Edit(markup => {
            W.Run end = Assert.Single(markup.Elements<W.Run>(), run =>
                run.Elements<W.FieldChar>().Any(marker => marker.FieldCharType?.Value == W.FieldCharValues.End));
            end.InsertBeforeSelf(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }));
            end.InsertBeforeSelf(new W.Run(new W.Text("STOREDRESULT")));
        });
        Assert.Empty(document.ValidateDocument());
        var afterEdit = document.ConvertToPdfWithEvidence(options);
        Assert.DoesNotContain(afterEdit.Warnings, item => item.Code == "native-field-result-unavailable");
        afterEdit.ThrowIfLoss();
        Assert.Single(first.Warnings, item => item.Code == "native-field-result-unavailable");
        Assert.Single(repeated.Warnings, item => item.Code == "native-field-result-unavailable");
        using var pdf = PdfPigDocument.Open(afterEdit.ToBytes());
        Assert.Contains("BEFORESTOREDRESULTAFTER", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)), StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_FieldCache_ComplexFieldAcrossParagraphsReportsOneOmission() {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph start = document.AddParagraph("BEFORE");
        start.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" LISTNUM CustomHeadings \\l 5 "))));
        WordParagraph end = document.AddParagraph();
        end.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }),
            new W.Run(new W.Text("AFTER"))));
        Assert.Empty(document.ValidateDocument());
        string[] xml = { start.Xml().OuterXml, end.Xml().OuterXml };
        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        Assert.Single(result.Warnings, item => item.Code == "native-field-result-unavailable");
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("BEFORE", visible, StringComparison.Ordinal);
        Assert.Contains("AFTER", visible, StringComparison.Ordinal);
        Assert.Equal(xml, new[] { start.Xml().OuterXml, end.Xml().OuterXml });
    }

    [Theory]
    [InlineData("footnote-missing", false, "missing", false)]
    [InlineData("endnote-missing", true, "missing", false)]
    [InlineData("footnote-hidden", false, "missing", true)]
    [InlineData("endnote-hidden", true, "missing", true)]
    [InlineData("footnote-empty", false, "empty", false)]
    [InlineData("endnote-empty", true, "empty", false)]
    public void SaveAsPdf_FieldCache_NoteFallbackReportsVisibleMissingResultsOnce(
        string caseId, bool endnote, string cache, bool hiddenField) {
        _ = caseId;
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph body = document.AddParagraph("BODY");
        if (endnote) body.AddEndNote("NOTEBEFORE");
        else body.AddFootNote("NOTEBEFORE");
        DocumentFormat.OpenXml.OpenXmlElement reference = endnote
            ? Assert.Single(body.Xml().Descendants<W.EndnoteReference>())
            : Assert.Single(body.Xml().Descendants<W.FootnoteReference>());
        string NoteXml() => (endnote
            ? (W.FootnoteEndnoteType)Assert.Single(WordPartXml.Endnotes(document)!.Elements<W.Endnote>(), item =>
                item.Id?.Value == ((W.EndnoteReference)reference).Id!.Value)
            : Assert.Single(WordPartXml.Footnotes(document)!.Elements<W.Footnote>(), item =>
                item.Id?.Value == ((W.FootnoteReference)reference).Id!.Value)).OuterXml;
        WordParagraph paragraph = endnote
            ? document.EndNotes.Single().Paragraphs!.First()
            : document.FootNotes.Single().Paragraphs!.First();
        if (hiddenField) {
            WordPartXml.EditStyles(document, styles => styles.Append(new W.Style(new W.StyleRunProperties(new W.Vanish())) {
                Type = W.StyleValues.Paragraph, StyleId = "HiddenMissingNoteField"
            }));
            paragraph.StyleId("HiddenMissingNoteField");
            paragraph.Edit(element => {
                foreach (W.Run run in element.Elements<W.Run>()) {
                    run.RunProperties ??= new W.RunProperties();
                    run.RunProperties.AddChild(new W.Vanish { Val = false }, true);
                }
            });
        }
        AppendDiagnosticField(paragraph, complex: !endnote, " LISTNUM CustomHeadings \\l 5 ", cache);
        paragraph.Edit(p => p.Append(new W.Run(new W.RunProperties(new W.Vanish { Val = false }), new W.Text("NOTEAFTER"))));
        // Repeated references retain one logical note and one field diagnostic.
        document.AddParagraph("REPEATEDBODY").Edit(p => p.Append(new W.Run(reference.CloneNode(true))));
        Assert.Empty(document.ValidateDocument());
        string sourceXml = NoteXml();

        var result = document.ConvertToPdfWithEvidence(FieldCacheDiagnosticOptions());
        var warnings = result.Warnings.Where(item => item.Code == "native-field-result-unavailable").ToArray();
        if (cache == "missing" && !hiddenField) {
            var warning = Assert.Single(warnings);
            Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
            Assert.StartsWith(endnote ? "endnote " : "footnote ", warning.Source, StringComparison.Ordinal);
        } else Assert.Empty(warnings);
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string visible = string.Concat(pdf.GetPages().SelectMany(page => page.Letters).Select(letter => letter.Value));
        Assert.Contains("NOTEBEFORE", visible, StringComparison.Ordinal);
        Assert.Contains("NOTEAFTER", visible, StringComparison.Ordinal);
        Assert.Contains("REPEATEDBODY", visible, StringComparison.Ordinal);
        Assert.Equal(sourceXml, NoteXml());
    }

    private static WordDocument CreateFieldCacheDiagnosticDocument() {
        WordDocument document = CreateJoinedParagraphDocument();
        // Use native PDF fonts so the no-loss gate isolates field results rather
        // than the deliberately disabled source-font embedding policy.
        WordPartXml.EditStyles(document, styles => {
            foreach (W.RunFonts fonts in styles.Descendants<W.RunFonts>()) {
                fonts.Ascii = "Helvetica";
                fonts.HighAnsi = "Helvetica";
                fonts.EastAsia = "Helvetica";
                fonts.ComplexScript = "Helvetica";
                fonts.AsciiTheme = null;
                fonts.HighAnsiTheme = null;
                fonts.EastAsiaTheme = null;
                fonts.ComplexScriptTheme = null;
            }
        });
        return document;
    }

    private static WordParagraph AddFieldCacheDiagnosticParagraph(WordDocument document, string story) => story switch {
        "body" => document.AddParagraph(),
        "table" => document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0],
        "header" => document.PageSetup.Header.AddParagraph(),
        "footer" => document.PageSetup.Footer.AddParagraph(),
        _ => throw new ArgumentOutOfRangeException(nameof(story))
    };

    private static void AppendDiagnosticField(WordParagraph paragraph, bool complex, string instruction, string cache,
        W.RunProperties? properties = null) {
        W.Run Run(params DocumentFormat.OpenXml.OpenXmlElement[] content) {
            var run = new W.Run();
            if (properties != null) run.Append(properties.CloneNode(true));
            run.Append(content);
            return run;
        }
        if (complex) {
            paragraph.Edit(p => p.Append(Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                Run(new W.FieldCode(instruction))));
            if (cache != "missing") paragraph.Edit(p => p.Append(Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate })));
            if (cache == "stored") paragraph.Edit(p => p.Append(Run(new W.Text("STOREDRESULT"))));
            paragraph.Edit(p => p.Append(Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        } else {
            var field = new W.SimpleField { Instruction = instruction };
            if (cache == "empty-run") field.Append(Run());
            else if (cache == "wrapped-empty-run") field.Append(new W.Hyperlink(Run()));
            else if (cache != "missing") field.Append(Run(new W.Text(cache == "stored" ? "STOREDRESULT" : string.Empty)));
            paragraph.Edit(p => p.Append(field));
        }
    }

    private static WordPdfExportOptions FieldCacheDiagnosticOptions() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}
