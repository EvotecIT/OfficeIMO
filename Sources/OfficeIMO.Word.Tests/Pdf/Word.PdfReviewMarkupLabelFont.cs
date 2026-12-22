using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string ReviewMarkupLabelFamily = "Label Family";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_DrawsBalloonLabelsInTheRegisteredFamily(bool substituteTimes) {
        // A commented paragraph and a deleted table cell, so the pane draws both kinds of balloon label.
        const string body =
            "<w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:t>Reviewed</w:t></w:r><w:commentRangeEnd w:id=\"1\"/>" +
            "<w:r><w:commentReference w:id=\"1\"/></w:r></w:p>" +
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:cellDel w:id=\"2\" " + ReviewMarkupRevision + "/></w:tcPr>" +
            "<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";
        const string comments = "<w:comments " + ReviewMarkupWordNamespaces + "><w:comment w:id=\"1\" w:author=\"Anna Smith\" w:initials=\"AS\">" +
            "<w:p><w:r><w:t>Check this.</w:t></w:r></w:p></w:comment></w:comments>";
        using WordDocument document = LoadReviewMarkupDocument(body, comments);
        var options = new WordPdfExportOptions {
            Markup = WordPdfMarkupView.AllMarkup,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(), FontFamily = ReviewMarkupLabelFamily }
        };
        if (substituteTimes) {
            // The family stands in for Times New Roman, the font Word writes balloon labels in.
            options.PdfOptions.RegisterNamedFontFamily(CreateReviewMarkupLabelFamily())
                .RegisterFontFamilySubstitution("Times New Roman", ReviewMarkupLabelFamily);
        } else {
            // Only the body font has a font program, so the labels take it rather than an unembedded Times.
            options.PdfOptions.RegisterFontFamily(PdfStandardFont.Helvetica, CreateReviewMarkupLabelFamily());
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToList();

        foreach (string label in new[] { "Commented", "[AS1]:", "Deleted", "Cells" }) {
            Assert.All(Assert.Single(words, word => word.Text == label).Letters,
                letter => Assert.EndsWith("LabelFamily-Bold", letter.FontName, StringComparison.Ordinal));
        }
        Assert.DoesNotContain(page.Letters, letter => letter.FontName.Contains("Times", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void SaveAsPdf_AllMarkupWithACommentMeetsPdfA2B() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("The commented text.").AddComment("A reviewer's comment.", "Reviewer", "RV");
        PdfEmbeddedFontFamily family = CreateReviewMarkupLabelFamily();
        PdfCreateOptions pdfOptions = new PdfCreateOptions {
                ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(),
                FontFamily = ReviewMarkupLabelFamily
            }
            .RegisterFontFamily(PdfStandardFont.Helvetica, family)
            .RegisterNamedFontFamily(family)
            .RegisterFontFamilySubstitution("Times New Roman", ReviewMarkupLabelFamily)
            .PdfA(PdfComplianceProfile.PdfA2B, "und")
            .RequireCompliance(PdfComplianceProfile.PdfA2B);

        // PDF/A requires every font embedded, which an unembedded Times label used to break.
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { PdfOptions = pdfOptions, Markup = WordPdfMarkupView.AllMarkup })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.All(Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "[RV1]:").Letters,
            letter => Assert.EndsWith("LabelFamily-Bold", letter.FontName, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_DrawsBalloonLabelsInBoldTimesWhenNoFontIsRegistered(bool portable) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("The commented text.").AddComment("A reviewer's comment.", "Reviewer", "RV");
        var options = new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup };
        if (portable) options.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();

        using PdfDocument converted = document.ToPdf(options, out OfficeConversionReport report);
        using PdfPigDocument pdf = PdfPigDocument.Open(converted.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        var label = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "[RV1]:").Letters;
        if (portable) {
            Assert.All(label, letter => Assert.Equal("Times-Bold", letter.FontName));
        } else {
            // An installed Times New Roman, or its compatible substitute, is embedded.
            Assert.All(label, letter => {
                Assert.Contains("Bold", letter.FontName, StringComparison.Ordinal);
                Assert.True(letter.FontName.Contains("Times", StringComparison.Ordinal) ||
                    letter.FontName.Contains("LiberationSerif", StringComparison.Ordinal), letter.FontName);
            });
        }
        // The label is not document text, so it reports no font substitution of its own.
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "font-family-substitution" &&
            item.Message.Contains("Times New Roman", StringComparison.Ordinal));
    }

    // The family has a bold face of its own, so the labels' font name shows they take it.
    private static PdfEmbeddedFontFamily CreateReviewMarkupLabelFamily() {
        int[] printable = Enumerable.Range(32, 95).ToArray();
        return new PdfEmbeddedFontFamily(ReviewMarkupLabelFamily, ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(printable),
            bold: ManagedTextShapingTestAssets.CreateFont(printable));
    }
}
