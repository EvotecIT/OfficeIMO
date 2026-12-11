using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfConversionLossPropagationTests {
    [Fact]
    public void ArtifactProofReadsTheSavedBytesWithoutSerializingAgain() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Original artifact")), new PdfConversionReport());
        byte[] original = result.ToBytes();
        result.Value.Paragraph(paragraph => paragraph.AddText("Added after serialization"));
        var options = new PdfConversionProofOptions();
        options.RequiredTextMarkers.Add("Original artifact");
        PdfConversionProofReport proof = result.AssessArtifactProof(original, options);
        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.DoesNotContain("Added after serialization", proof.ExtractedText, StringComparison.Ordinal);
        Assert.Equal(original.Length, proof.ArtifactByteCount);
        using var sha = System.Security.Cryptography.SHA256.Create();
        Assert.Equal(BitConverter.ToString(sha.ComputeHash(original)).Replace("-", string.Empty).ToLowerInvariant(), proof.ArtifactSha256);
    }

    [Fact]
    public void ArtifactProofPreservesTypedConversionLossForStrictAcceptance() {
        var sourceReport = new PdfConversionReport();
        sourceReport.Add(new PdfConversionWarning(
            "source",
            "SOURCE_OMISSION",
            "source:1",
            "Source content was omitted.",
            PdfConversionWarningSeverity.Warning,
            OfficeConversionLossKind.Omission));
        var conversion = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Content")),
            new PdfConversionReport())
            .WithSourceConversionReport(sourceReport);

        PdfConversionProofReport proof = conversion.AssessProof();
        OfficeConversionReport commonReport = proof;

        OfficeDiagnostic diagnostic = Assert.Single(commonReport.Diagnostics);
        Assert.True(commonReport.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Equal("source", diagnostic.Format);
        Assert.Equal("source:1", diagnostic.Location);
        Assert.ThrowsAny<OfficeConversionException>(commonReport.ThrowIfLoss);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImageExportCapturesLateInformationalLossAndRejectsItBeforeDelivery(bool streamed) {
        var report = new PdfConversionReport();
        PdfDocument document = PdfDocument.Create().Deferred(_ => {
            report.Add(new PdfConversionWarning("renderer", "LateLoss", "page:1", "Late omission",
                PdfConversionWarningSeverity.Information, OfficeConversionLossKind.Omission));
            return item => item.Paragraph(paragraph => paragraph.AddText("Content"));
        });
        var conversion = new PdfDocumentConversionResult(document, report);
        var operation = conversion.CreateImageExportOperation(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Empty(conversion.Warnings);

        OfficeImageExportResult image = Assert.Single(streamed
            ? operation.Export()
            : conversion.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg }));
        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == "LateLoss" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        var strict = new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, LossPolicy = OfficeLossPolicy.Fail, Policy = new OfficeImageExportPolicy { RequireNoFailures = false } };
        int delivered = 0;
        var failure = Assert.Throws<OfficeIMO.OfficeConversionException>(() => {
            if (streamed) conversion.CreateImageExportOperation(strict).ExportEach(_ => delivered++);
            else conversion.ToImages(strict);
        });
        Assert.Equal(0, delivered);
        Assert.Contains(Assert.IsType<OfficeIMO.OfficeConversionReport>(failure.Report).Diagnostics, diagnostic => diagnostic.Code == "LateLoss");
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    [InlineData(OfficeConversionLossKind.Failure)]
    public void ImageExportRetainsExactLossFromAnEarlierSemanticProjectionStage(OfficeConversionLossKind lossKind) {
        var sourceReport = new PdfConversionReport();
        sourceReport.Add(new PdfConversionWarning("source", "UnsupportedObject", "source:1", "Object omitted",
            PdfConversionWarningSeverity.Information, lossKind));
        var conversion = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Content")), new PdfConversionReport())
            .WithSourceConversionReport(sourceReport);
        var permissive = new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            Policy = new OfficeImageExportPolicy { RequireNoFailures = false }
        };
        OfficeImageExportResult image = Assert.Single(conversion.ToImages(permissive));
        OfficeImageExportDiagnostic projected = Assert.Single(image.Diagnostics,
            diagnostic => diagnostic.Code == "UnsupportedObject");
        Assert.Equal(lossKind, projected.LossKind);
        Assert.Equal("source:1", projected.Source);
        OfficeDiagnostic fidelity = Assert.Single(image.CreateReport().Diagnostics,
            diagnostic => diagnostic.Code == "UnsupportedObject");
        Assert.Equal(lossKind, fidelity.LossKind);
        Assert.Equal("source", fidelity.Format);
        Assert.Equal("source:1", fidelity.Location);
        var strict = new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, LossPolicy = OfficeLossPolicy.Fail, Policy = new OfficeImageExportPolicy { RequireNoFailures = false } };
        var failure = Assert.Throws<OfficeIMO.OfficeConversionException>(() => conversion.CreateImageExportOperation(strict).Export());
        Assert.Contains(Assert.IsType<OfficeIMO.OfficeConversionReport>(failure.Report).Diagnostics, diagnostic =>
            diagnostic.Code == "UnsupportedObject" && diagnostic.LossKind == lossKind);
    }

    [Fact]
    public void ImageExportFailsClosedWhenAnUpstreamReportViolatesTheTypedLossContract() {
        var conversion = new PdfDocumentConversionResult(
                PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Content")),
                new PdfConversionReport())
            .WithSourceConversionReport(new AggregateOnlyLossReport());

        OfficeImageExportPolicyException failure = Assert.Throws<OfficeImageExportPolicyException>(() =>
            conversion.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg }));

        OfficeImageExportDiagnostic diagnostic = Assert.Single(failure.Diagnostics,
            item => item.Code == "source-conversion-diagnostic-contract-mismatch");
        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        OfficeDiagnostic contractFailure = Assert.Single(
            conversion.Diagnostics,
            item => item.Code == "conversion-report-untyped-loss");
        Assert.Equal(OfficeConversionLossKind.Failure, contractFailure.LossKind);
        PdfConversionProofReport proof = conversion.AssessProof();
        Assert.Contains(proof.Diagnostics,
            item => item.Code == "conversion-report-untyped-loss"
                && item.LossKind == OfficeConversionLossKind.Failure);
        Assert.ThrowsAny<OfficeConversionException>(proof.ThrowIfLoss);
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    [InlineData(OfficeConversionLossKind.Failure)]
    public void InformationalLossSurvivesResultSnapshotsAndStrictAcceptance(OfficeConversionLossKind lossKind) {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning("format-renderer", "RasterFallback", "source:1",
            "A vector was rasterized.", PdfConversionWarningSeverity.Information, lossKind));
        var result = new PdfDocumentConversionResult(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Content")), report);

        Assert.Equal(lossKind, Assert.Single(result.Warnings).LossKind);
        Assert.True(result.HasLoss);
        Assert.Equal(PdfConversionFidelityStatus.Degraded, result.Report.FidelityStatus);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        result.ToBytes();
        Assert.Equal(lossKind, Assert.Single(result.Warnings).LossKind);
    }

    [Fact]
    public void DiagnosticSeverityRetainsItsLegacyDefaultsWithoutInventingInformationalLoss() {
        Assert.Equal(OfficeConversionLossKind.None,
            new PdfConversionWarning("renderer", "Info", "page:1", "Retained metadata", PdfConversionWarningSeverity.Information).LossKind);
        Assert.Equal(OfficeConversionLossKind.Approximation,
            new PdfConversionWarning("renderer", "Fallback", "page:1", "Approximate layout").LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure,
            new PdfConversionWarning("renderer", "Error", "page:1", "Cannot render", PdfConversionWarningSeverity.Error).LossKind);
    }

    [Fact]
    public void ExcelTableOnlyProjectionTreatsOmittedPageContentAsLoss() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Invoice reference INV-1001"))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfExcelTableImportResult result = logical.ConvertToExcelWithEvidence();
        using (result.Value) {
            Assert.Empty(result.Report.Entries);
            Assert.True(result.Report.HasOmittedPageContent);
            Assert.True(result.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        }
    }

    [Fact]
    public void WordProjectionRetainsInformationalLossSemantics() {
        var shared = new PdfConversionReport();
        shared.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "PdfVisualOnlyObject",
            "page:1",
            "The object was retained only as a visual fallback.",
            PdfConversionWarningSeverity.Information,
            OfficeConversionLossKind.Approximation));

        var report = new PdfWordConversionReport(shared);

        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void SemanticHtmlReportsLayoutReconstructionAsTypedLoss() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Invoice reference INV-1001"))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfHtmlConversionResult result = logical.ToHtmlResult(PdfHtmlExportOptions.CreateSemanticProfile());

        Assert.True(result.Report.HasLoss);
        Assert.Contains(result.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfSemanticLayoutReflowed &&
            warning.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
    }

    [Fact]
    public void EditablePowerPointReportsReconstructionAsTypedLoss() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Invoice reference INV-1001"))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfPowerPointConversionResult result = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (result.Value) {
            Assert.True(result.Report.HasLoss);
            Assert.Contains(result.Report.Warnings, static warning =>
                warning.Code == "pdf-editable-content-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Approximation);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        }
    }

    private sealed class AggregateOnlyLossReport : OfficeConversionReport {
        protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
        private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; } =
            Array.Empty<OfficeDiagnostic>();

        public override bool HasLoss => true;

    }
}
