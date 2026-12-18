using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using System.Text;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfReverseAttachmentLossTests {
    [Fact]
    public void SelectedPageWordConversionReportsSourceTaggedStructureLoss() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions {
                TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers
            })
            .Paragraph(paragraph => paragraph.AddText("First invoice page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second invoice page"))
            .ToBytes();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentReadResult selected = opened.Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });
        Assert.Null(selected.Catalog.TaggedContent);

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) }
        });
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                int.Parse(warning.Details["StructureElementCount"], System.Globalization.CultureInfo.InvariantCulture) > 0);
        }

        PdfHtmlConversionResult html = opened.ToHtmlResult(new PdfHtmlExportOptions {
            PageSelector = OfficePageSelector.FromRange(1, 1)
        });
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfTaggedStructureOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);

        PdfWordExportOptions visualWordOptions = PdfWordExportOptions.CreateVisualPages();
        visualWordOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfWordConversionResult visualWord = opened.ConvertToWordWithEvidence(visualWordOptions);
        using (visualWord.Value) {
            Assert.True(visualWord.HasLoss);
            Assert.Contains(visualWord.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }

        PdfPowerPointExportOptions visualPowerPointOptions = PdfPowerPointExportOptions.CreateVisualPages();
        visualPowerPointOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfPowerPointConversionResult visualPowerPoint = opened.ConvertToPowerPointWithEvidence(visualPowerPointOptions);
        using (visualPowerPoint.Value) {
            Assert.True(visualPowerPoint.Report.HasOmittedPageContent);
            Assert.Contains(visualPowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void AttachmentOnlyPdfReportsLossInEditableWordAndHtml() {
        byte[] source = PdfDocument.Create()
            .AttachFile("invoice.xml", Encoding.UTF8.GetBytes("<invoice />"), "application/xml")
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfDocumentInfo logicalInfo = PdfDocument.Load(source).Inspect();
        Assert.Single(logicalInfo.Attachments);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.True(word.HasLoss);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-attachments-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["AttachmentCount"] == "1");
            Assert.ThrowsAny<OfficeConversionException>(() => word.ThrowIfLoss());
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.True(html.HasLoss);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfAttachmentsOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.ThrowsAny<OfficeConversionException>(() => html.ThrowIfLoss());

        byte[] visualSource = PdfDocument.Create()
            .AttachFile("invoice.xml", Encoding.UTF8.GetBytes("<invoice />"), "application/xml")
            .Paragraph(paragraph => paragraph.AddText("Invoice"))
            .ToBytes();
        PdfWordConversionResult visualWord = PdfDocument.Load(new System.IO.MemoryStream(visualSource))
            .ConvertToWordWithEvidence(PdfWordExportOptions.CreateVisualPages());
        using (visualWord.Value) {
            Assert.Contains(visualWord.Report.Warnings, static warning =>
                warning.Code == "pdf-attachments-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["AttachmentCount"] == "1");
        }
    }

    [Fact]
    public void SelectedPageConversionsStillReportDocumentWideAttachmentLoss() {
        byte[] source = PdfDocument.Create()
            .AttachFile("invoice.xml", Encoding.UTF8.GetBytes("<invoice />"), "application/xml")
            .Paragraph(paragraph => paragraph.AddText("First invoice page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second invoice page"))
            .ToBytes();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentReadResult selected = opened.Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });
        Assert.Empty(selected.Catalog.Attachments);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected);
        Assert.Equal(1, scope.AttachmentCount);

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) }
        });
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-attachments-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["AttachmentCount"] == "1");
        }

        PdfHtmlConversionResult html = opened.ToHtmlResult(new PdfHtmlExportOptions {
            PageSelector = OfficePageSelector.FromRange(1, 1)
        });
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfAttachmentsOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);

        PdfExcelTableImportResult excel = selected.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPoint = selected.ConvertToPowerPointWithEvidence();
        using (excel.Value)
        using (powerPoint.Value) {
            Assert.Equal(1, excel.Report.SourceScope.AttachmentCount);
            Assert.Equal(1, powerPoint.Report!.SourceScope!.AttachmentCount);
            Assert.True(excel.HasLoss);
            Assert.True(powerPoint.HasLoss);
        }

        PdfPowerPointExportOptions visualOptions = PdfPowerPointExportOptions.CreateVisualPages();
        visualOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfPowerPointConversionResult visual = opened.ConvertToPowerPointWithEvidence(visualOptions);
        using (visual.Value) {
            Assert.True(visual.Report.HasOmittedPageContent);
            Assert.Contains(visual.Report.Warnings, static warning =>
                warning.Code == "pdf-attachments-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["Count"] == "1");
            Assert.ThrowsAny<OfficeConversionException>(() => visual.ThrowIfLoss());
        }
    }

    [Fact]
    public void VisualWordAndPowerPointReportDocumentNavigationOmissions() {
        PdfCreateOptions options = new PdfCreateOptions { CreateOutlineFromHeadings = true }
            .OpenAction(1, destinationMode: PdfOpenActionDestinationMode.Fit);
        byte[] source = PdfDocument.Create(options)
            .H1("Invoice")
            .ToBytes();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(PdfWordExportOptions.CreateVisualPages());
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-catalog-actions-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-outline-hierarchy-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }

        PdfPowerPointConversionResult powerPoint = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateVisualPages());
        using (powerPoint.Value) {
            Assert.True(powerPoint.Report.HasOmittedPageContent);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-document-actions-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-outlines-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void VisualPageReportsOnlySelectedPageInteractionsAsOmitted() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddHyperlink("First", "https://example.com/first"))
            .TextAnnotation("First note")
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddHyperlink("Second", "https://example.com/second"))
            .TextAnnotation("Second note")
            .ToBytes();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        Assert.All(opened.Inspect().Pages, static page => {
            Assert.NotEmpty(page.LinkAnnotations);
            Assert.NotEmpty(page.Annotations);
        });

        PdfWordExportOptions wordOptions = PdfWordExportOptions.CreateVisualPages();
        wordOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(2) };
        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(wordOptions);
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-links-not-reconstructed" && warning.Source == "Page 2/Links" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-annotations-not-reconstructed" && warning.Source == "Page 2/Annotations" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.DoesNotContain(word.Report.Warnings, static warning => warning.Source.StartsWith("Page 1/", StringComparison.Ordinal));
        }

        PdfPowerPointExportOptions powerPointOptions = PdfPowerPointExportOptions.CreateVisualPages();
        powerPointOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(2) };
        PdfPowerPointConversionResult powerPoint = opened.ConvertToPowerPointWithEvidence(powerPointOptions);
        using (powerPoint.Value) {
            Assert.True(powerPoint.Report.HasOmittedPageContent);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-links-not-reconstructed" && warning.Source == "PDF page 2/Links" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-annotations-not-reconstructed" && warning.Source == "PDF page 2/Annotations" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.DoesNotContain(powerPoint.Report.Warnings, static warning => warning.Source.StartsWith("PDF page 1/", StringComparison.Ordinal));
        }
    }

    [Fact]
    public void VisualPageReportsUnsupportedLinkActionThatTypedLinkReaderSkips() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddHyperlink("Invoice link", "https://example.com/invoice"))
            .ToBytes();
        byte[] marker = Encoding.ASCII.GetBytes("/S /URI");
        int actionOffset = -1;
        for (int index = 0; index <= source.Length - marker.Length; index++) {
            if (!source.AsSpan(index, marker.Length).SequenceEqual(marker)) continue;
            actionOffset = index;
            break;
        }
        Assert.True(actionOffset >= 0);
        source[actionOffset + 4] = (byte)'F';
        source[actionOffset + 5] = (byte)'o';
        source[actionOffset + 6] = (byte)'o';
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfPageInfo page = Assert.Single(opened.Inspect().Pages);
        Assert.Empty(page.LinkAnnotations);
        Assert.Contains(page.Annotations, static annotation => annotation.Subtype == "Link");

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(PdfWordExportOptions.CreateVisualPages());
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-links-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
        PdfPowerPointConversionResult powerPoint = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateVisualPages());
        using (powerPoint.Value) {
            Assert.True(powerPoint.Report.HasOmittedPageContent);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-links-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Theory]
    [InlineData(PdfHtmlProfile.Semantic, true, true, 0)]
    [InlineData(PdfHtmlProfile.Semantic, true, false, 0)]
    [InlineData(PdfHtmlProfile.Semantic, false, true, 3)]
    [InlineData(PdfHtmlProfile.Semantic, false, false, 4)]
    [InlineData(PdfHtmlProfile.PositionedReview, true, true, 0)]
    [InlineData(PdfHtmlProfile.PositionedReview, true, false, 4)]
    [InlineData(PdfHtmlProfile.PositionedReview, false, true, 3)]
    [InlineData(PdfHtmlProfile.PositionedReview, false, false, 4)]
    public void HtmlReportsOnlyMetadataFieldsActuallyOmitted(
        PdfHtmlProfile profile,
        bool includeMetadata,
        bool emitDocumentShell,
        int omittedFieldCount) {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Invoice"))
            .ToBytes();
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(source)).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Invoice title", Author = "Invoice author", Subject = "Invoice subject", Keywords = "invoice" }));
        var options = new PdfHtmlExportOptions {
            Profile = profile,
            IncludeMetadata = includeMetadata,
            DocumentOutput = { Shell = emitDocumentShell ? OfficeHtmlShell.Document : OfficeHtmlShell.Fragment }
        };

        PdfHtmlConversionResult result = document.ToHtmlResult(options);
        PdfConversionWarning[] warnings = result.Report.Warnings
            .Where(static item => item.Code == OfficeDiagnosticCodes.PdfMetadataOmitted).ToArray();
        if (omittedFieldCount == 0) {
            Assert.Empty(warnings);
        } else {
            PdfConversionWarning warning = Assert.Single(warnings);
            Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
            Assert.StartsWith(omittedFieldCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " PDF ",
                warning.Message, StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData(PdfHtmlProfile.Semantic)]
    [InlineData(PdfHtmlProfile.PositionedReview)]
    public void HtmlRequireNoLossRejectsDisabledMetadata(PdfHtmlProfile profile) {
        PdfDocument source = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create()
                .Paragraph(paragraph => paragraph.AddText("Invoice"))
                .ToBytes())).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Author = "Invoice author" }));
        PdfHtmlConversionResult retained = source.ToHtmlResult(new PdfHtmlExportOptions {
            Profile = profile,
            IncludeMetadata = true
        });
        Assert.DoesNotContain(retained.Report.Warnings, static warning => warning.Code == OfficeDiagnosticCodes.PdfMetadataOmitted);

        PdfHtmlConversionResult omitted = source.ToHtmlResult(new PdfHtmlExportOptions {
            Profile = profile,
            IncludeMetadata = false
        });
        Assert.True(omitted.HasLoss);
        Assert.Contains(omitted.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfMetadataOmitted && warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.ThrowsAny<OfficeConversionException>(() => omitted.ThrowIfLoss());
    }
}
