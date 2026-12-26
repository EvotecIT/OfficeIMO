using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageFootnoteTests {
    [Theory]
    [InlineData(true, "Content")]
    [InlineData(false, "Separator")]
    [InlineData(true, "Continuation")]
    [InlineData(false, "Notice")]
    public void DefinitionRejectsEffectiveAnchoredParagraphContentWithoutAppendingCapturedBlocks(bool inherited, string location) {
        PdfCreateOptions options = Options();
        if (inherited) options.DefaultParagraphStyle = AnchoredNoteParagraphStyle();
        var document = PdfDocument.Create(options);
        document.Content.Paragraph("ExistingBody", style: Style());
        Action<PdfContentBuilder> unsupported = body => body.Paragraph("RejectedConstraint", style: inherited ? null : AnchoredNoteParagraphStyle());
        Action<PdfContentBuilder> valid = body => body.Paragraph("NoteBody", style: Style());
        var noteOptions = new PdfFootnoteOptions {
            Separator = location == "Separator" ? unsupported : null,
            ContinuationSeparator = location == "Continuation" ? unsupported : null,
            ContinuationNotice = location == "Notice" ? unsupported : null
        };

        Assert.Throws<NotSupportedException>(() => document.Content.DefineFootnote(location == "Content" ? unsupported : valid, noteOptions));

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal("ExistingBody", pdf.GetPage(1).Text);
    }

    [Fact]
    public void ReferencingPageDefaultsCannotIntroduceAnchoredNoteParagraphContent() {
        var document = PdfDocument.Create(Options());
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("RejectedConstraint"));
        document.Compose(pages => pages.Page(page => {
            page.DefaultParagraphStyle(AnchoredNoteParagraphStyle());
            page.Content(body => body.Paragraph(paragraph => paragraph.AddRuns(new[] {
                PdfTextRun.Create("Reference").WithFootnoteReference(note)
            }), style: Style()));
        }));

        Assert.Throws<NotSupportedException>(() => document.ToBytes());
    }

    [Fact]
    public void ExplicitNoteStylesPreserveTheirOwnConstraintsWhenDefaultsKeepWithNext() {
        PdfCreateOptions options = Options();
        options.DefaultParagraphStyle = new PdfParagraphStyle { KeepWithNext = true };
        options.DefaultImageStyle = new PdfImageStyle { KeepWithNext = true };
        options.DefaultHorizontalRuleStyle = new PdfHorizontalRuleStyle { KeepWithNext = true };
        var document = PdfDocument.Create(options);
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => {
            body.Paragraph("SupportedNote", style: Style());
            body.Image(PdfPngTestImages.Create16BitRgbPng(), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(4), style: new PdfImageStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
            body.HorizontalRule(style: new PdfHorizontalRuleStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
        });
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("SupportedNote", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    // Two of the three lines fit on a page. The limits on single lines would keep all three together.
    [Fact]
    public void NoteLinesThatFitAPageAloneAreNotCutToAvoidASingleLine() {
        PdfCreateOptions options = Options();
        options.DefersOversizedFootnotes = true;
        var document = PdfDocument.Create(options);
        PdfParagraphStyle tall = Style();
        tall.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(40));
        tall.WidowControl = true;
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("First\nSecond\nThird", style: tall));
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        foreach (string line in new[] { "First", "Second", "Third" }) {
            var letters = Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()), word => word.Text == line).Letters;
            Assert.InRange(letters[0].StartBaseLine.Y, 20D, 120D);
        }
    }

    [Fact]
    public void ContinuationNoticeBelowThePageReportsItsLoss() {
        var report = new PdfConversionReport();
        PdfCreateOptions options = Options().ReportDiagnosticsTo(report, "Notes");
        options.DefersOversizedFootnotes = true;
        var document = PdfDocument.Create(options);
        PdfParagraphStyle tall = Style();
        tall.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(70));
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("First\nSecond\nThird", style: tall),
            new PdfFootnoteOptions { Placement = PdfFootnotePlacement.BeneathText, ContinuationNotice = body => body.Paragraph("Notice", style: tall) });
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());

        document.ToBytes(options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains(report.Warnings, warning => warning.Code == "footnote-page-bounds-clipped");
    }

    // Imported documents keep a note line that no page can hold. What the page cuts off is reported.
    [Theory]
    [InlineData(PdfFootnotePlacement.BottomOfPage)]
    [InlineData(PdfFootnotePlacement.BeneathText)]
    public void NoteLineTallerThanThePageReportsItsLoss(PdfFootnotePlacement placement) {
        var report = new PdfConversionReport();
        PdfCreateOptions options = Options().ReportDiagnosticsTo(report, "Notes");
        options.DefersOversizedFootnotes = true;
        var document = PdfDocument.Create(options);
        PdfParagraphStyle tall = Style();
        tall.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(200));
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("TallNote", style: tall), new PdfFootnoteOptions { Placement = placement });
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());

        document.ToBytes(options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Single(report.Warnings, warning => warning.Code == "footnote-page-bounds-clipped");
        Assert.True(report.HasLoss);
    }

    private static PdfParagraphStyle AnchoredNoteParagraphStyle() => new() {
        AnchoredCanvas = new PdfCanvasBlock(new PdfPageCanvas().ForegroundImage(PdfPngTestImages.Create16BitRgbPng(), 0, 0, 4, 4).Items)
    };
}
