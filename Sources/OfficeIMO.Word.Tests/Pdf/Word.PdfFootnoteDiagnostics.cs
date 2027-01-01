using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("body")]
    [InlineData("table")]
    [InlineData("control")]
    public void SaveAsPdf_ReferencedFootnoteFlowFallbackReportsApproximationOnce(string context) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        // Columns in the layout of Word 2010 remain outside the qualified page-footnote profile;
        // exercise the real fallback without treating supported notes as lossy.
        source.Sections[0].ColumnCount = 2;
        source.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        WordParagraph paragraph = context == "table"
            ? source.AddTable(1, 1, WordTableStyle.TableNormal).Rows[0].Cells[0].Paragraphs[0].Text("BODY")
            : source.AddParagraph("BODY");
        paragraph.AddFootnote("FOOTNOTEALPHA");
        paragraph.AddFootnote("FOOTNOTEBETA");
        if (context == "control") {
            WordPartXml.EditBody(source, body => {
                W.Paragraph target = body.Elements<W.Paragraph>().Single(item => item.InnerText == "BODY");
                target.InsertBeforeSelf(new W.SdtBlock(new W.SdtContentBlock(target.CloneNode(true))));
                target.Remove();
            });
        }
        source.AddParagraph("LASTBODY");

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        Assert.Equal(2, WordPartXml.Document(document)
            .Descendants<W.FootnoteReference>().Count());
        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        foreach (string token in new[] { "BODY", "LASTBODY", "FOOTNOTEALPHA", "FOOTNOTEBETA" })
            Assert.Contains(token, text, StringComparison.Ordinal);

        // Both notes and duplicate traversal wrappers share one placement
        // approximation for this conversion; their text is retained.
        var warning = Assert.Single(result.Warnings,
            item => item.Code == "native-footnote-placement-approximated");
        Assert.Equal(OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.True(result.HasLoss);
        Assert.True(result.Report.HasLoss);
        Assert.Equal(PdfConversionFidelityStatus.Degraded, result.Report.FidelityStatus);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_StoredUnreferencedFootnotesDoNotReportAPlacementApproximation(bool storedOrdinaryNote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordParagraph paragraph = source.AddParagraph("BODY");
        if (storedOrdinaryNote) {
            paragraph.AddFootnote("STOREDONLYNOTE");
            paragraph.Edit(p => Assert.Single(p.Descendants<W.FootnoteReference>()).Parent!.Remove());
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        Assert.Empty(WordPartXml.Document(document).Descendants<W.FootnoteReference>());
        W.Footnote[] stored = WordPartXml.Footnotes(document)!.Elements<W.Footnote>().ToArray();
        Assert.Contains(stored, note => note.Type?.Value == W.FootnoteEndnoteValues.Separator);
        Assert.Contains(stored, note => note.Type?.Value == W.FootnoteEndnoteValues.ContinuationSeparator);
        Assert.Equal(storedOrdinaryNote ? 1 : 0, stored.Count(note => note.Id?.Value > 0));

        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("BODY", text, StringComparison.Ordinal);
        Assert.DoesNotContain("STOREDONLYNOTE", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Warnings,
            warning => warning.Code == "native-footnote-placement-approximated");
    }

    [Fact]
    public void SaveAsPdf_EndnoteOnlyDoesNotReportAFootnotePlacementApproximation() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph("BODY").AddEndnote("ENDNOTEBODY");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        W.Document root = WordPartXml.Document(document);
        Assert.Empty(root.Descendants<W.FootnoteReference>());
        Assert.Single(root.Descendants<W.EndnoteReference>());

        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("BODY", text, StringComparison.Ordinal);
        Assert.Contains("ENDNOTEBODY", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Warnings,
            warning => warning.Code == "native-footnote-placement-approximated");
    }

    private static WordDocument CreateFootnoteDiagnosticDocument() {
        WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.DocDefaults = new W.DocDefaults(new W.RunPropertiesDefault(new W.RunPropertiesBaseStyle(
            new W.RunFonts { Ascii = "Arial", HighAnsi = "Arial" }, new W.FontSize { Val = "24" }))));
        return document;
    }

    private static WordPdfExportOptions FootnoteDiagnosticOptions() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}
