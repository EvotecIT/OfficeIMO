using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using V = DocumentFormat.OpenXml.Vml;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InactiveStoredRunningControlDoesNotReportAnOmission(bool evenHeader) {
        using WordDocument source = CreateRunningDiagnosticScopeDocument(evenHeader, active: false);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        Assert.Single(WordPartXml.Headers(document)
            .SelectMany(header => header.Descendants<W.SdtRun>()));
        var result = document.ConvertToPdfWithEvidence(RunningDiagnosticScopeOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var page = Assert.Single(pdf.GetPages());
        Assert.Contains("ACTIVE", page.Text);
        Assert.Contains("BODY", page.Text);
        Assert.DoesNotContain("PREFIX", page.Text);
        Assert.Empty(page.GetImages());
        Assert.DoesNotContain(result.Warnings,
            warning => warning.Code == "native-header-footer-content-control-unsupported");
    }

    [Fact]
    public void SaveAsPdf_ActiveUnsupportedRunningControlReportsItsParagraphOnce() {
        using WordDocument source = CreateRunningDiagnosticScopeDocument(evenHeader: false, active: true);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        Assert.Empty(document.ValidateDocument());
        var result = document.ConvertToPdfWithEvidence(RunningDiagnosticScopeOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var page = Assert.Single(pdf.GetPages());
        Assert.Contains("PREFIX", page.Text);
        Assert.Contains("BODY", page.Text);
        var warning = Assert.Single(result.Warnings,
            item => item.Code == "native-header-footer-content-control-unsupported");
        Assert.Equal("first header", warning.Source);
        Assert.Equal(OfficeIMO.OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
    }

    private static WordDocument CreateRunningDiagnosticScopeDocument(bool evenHeader, bool active) {
        WordDocument document = WordDocument.Create();
        document.PageSetup.DifferentFirstPage = true;
        document.PageSetup.DifferentOddAndEvenPages = true;
        _ = document.PageSetup.Header;
        RequireSectionHeader(document, 0, W.HeaderFooterValues.Default).AddParagraph("ACTIVE");
        WordHeader target = RequireSectionHeader(document, 0,
            evenHeader ? W.HeaderFooterValues.Even : W.HeaderFooterValues.First);

        WordPartView part = WordPackageView.PartContaining(document, target.StoryRoot)!;
        Assert.Contains(WordPackageXml.Parts(document, WordPackageView.HeaderRelationshipType), header => header.PartName == part.PartName);
        byte[] png = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Black), OfficeImageExportFormat.Png);
        string relationshipId = WordPackageXml.AddPart(document, part.PartName, WordPackageView.ImageRelationshipType, "image/png",
            "/word/media/image.png", png).RelationshipId;
        var picture = new W.Picture(new V.Shape(new V.ImageData { RelationshipId = relationshipId }) {
            Id = "SyntheticStoredPicture", Style = "width:12pt;height:12pt"
        });
        // This unsupported gallery carrier contains a valid, task-owned VML
        // image cache. It is distinct from supported w:picture SDT controls.
        var control = new W.SdtRun(new W.SdtProperties(new W.SdtId { Val = 321 },
            new W.SdtContentDocPartObject(new W.DocPartGallery { Val = "Synthetic gallery" })),
            new W.SdtContentRun(new W.Run(picture)));
        var paragraph = new W.Paragraph();
        for (int index = 0; index < 6; index++) {
            paragraph.Append(new W.Run(new W.Text("PREFIX ") {
                Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
            }));
        }
        paragraph.Append(control);
        target.Edit(document, header => {
            header.RemoveAllChildren();
            header.Append(paragraph);
        });
        document.AddParagraph("BODY");
        // Keep the native parts and references intact while changing which
        // stored variants are eligible for this conversion.
        if (!active || evenHeader) WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.RemoveAllChildren<W.TitlePage>());
        if (!active || !evenHeader) WordPartXml.EditSettings(document, settings => settings.RemoveAllChildren<W.EvenAndOddHeaders>());
        return document;
    }

    private static WordPdfExportOptions RunningDiagnosticScopeOptions() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}
