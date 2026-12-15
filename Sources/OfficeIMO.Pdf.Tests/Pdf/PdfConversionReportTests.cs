using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfConversionReportTests {
    [Fact]
    public void PdfRenderCapabilityDiagnostic_ExposesCanonicalLossKind() {
        PdfRenderCapability simplified = PdfRenderCapabilities.Current.Entries.First(static capability =>
            capability.SupportLevel == PdfRenderSupportLevel.Simplified);
        PdfRenderCapability unsupported = PdfRenderCapabilities.Current.Entries.First(static capability =>
            capability.SupportLevel == PdfRenderSupportLevel.Unsupported);

        Assert.Equal(
            OfficeConversionLossKind.Approximation,
            new PdfRenderCapabilityDiagnostic(simplified).LossKind);
        Assert.Equal(
            OfficeConversionLossKind.Omission,
            new PdfRenderCapabilityDiagnostic(unsupported).LossKind);
    }

    [Fact]
    public void PdfConversionWarning_ProjectsOwnerAndLocationWithSafeMessageFallback() {
        var warning = new PdfConversionWarning(
            "OfficeIMO.Tests",
            "EmptyMessage",
            "page:1",
            string.Empty,
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission);

        OfficeDiagnostic diagnostic = warning.ToFidelityDiagnostic();

        Assert.Equal("OfficeIMO.Tests", diagnostic.Format);
        Assert.Equal("page:1", diagnostic.Location);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.False(string.IsNullOrWhiteSpace(diagnostic.Message));
    }

    [Fact]
    public void PdfConversionReport_SummarizeGroupsWarningsForProofAndWrapperRouting() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "UnsupportedShape",
            "word:shape[1]",
            "Shape was simplified."));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "UnsupportedShape",
            "word:shape[2]",
            "Shape was simplified."));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Excel.Pdf",
            "FormulaValueMissing",
            "sheet:Summary!C4",
            "Formula value was unavailable.",
            OfficeDiagnosticSeverity.Error));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Pdf",
            "ConversionContext",
            string.Empty,
            "Conversion used fallback profile.",
            OfficeDiagnosticSeverity.Information));

        PdfConversionReportSummary summary = report.Summarize();

        Assert.True(summary.HasWarnings);
        Assert.True(summary.HasErrors);
        Assert.Equal(4, summary.TotalCount);
        Assert.Equal(1, summary.InformationCount);
        Assert.Equal(2, summary.WarningCount);
        Assert.Equal(1, summary.ErrorCount);
        Assert.Equal(2, summary.ConverterCounts["OfficeIMO.Word.Pdf"]);
        Assert.Equal(1, summary.ConverterCounts["OfficeIMO.Excel.Pdf"]);
        Assert.Equal(2, summary.CodeCounts["UnsupportedShape"]);
        Assert.Equal(1, summary.CodeCounts["FormulaValueMissing"]);
        Assert.Equal(1, summary.SourceCounts["word:shape[1]"]);
        Assert.False(summary.SourceCounts.ContainsKey(string.Empty));
    }

    [Fact]
    public void PdfConversionReport_ClassifiesFaithfulSubstitutedAndDegradedResults() {
        var report = new PdfConversionReport();
        Assert.Equal(PdfConversionFidelityStatus.Faithful, report.FidelityStatus);

        report.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "font-family-substitution",
            "word:font[Calibri]",
            "Calibri was substituted."));
        Assert.Equal(PdfConversionFidelityStatus.FaithfulWithSubstitutions, report.FidelityStatus);

        report.Add(new PdfConversionWarning(
            "OfficeIMO.Pdf",
            "unsupported-font-ligature-substitution",
            "word:paragraph[1]",
            "A requested OpenType ligature was simplified."));
        Assert.Equal(PdfConversionFidelityStatus.FaithfulWithSubstitutions, report.FidelityStatus);

        report.Add(new PdfConversionWarning(
            "OfficeIMO.PowerPoint.Pdf",
            "font-family-substitution",
            "powerpoint:slide[1]/shape[1]",
            "A presentation font family was substituted."));
        Assert.Equal(PdfConversionFidelityStatus.FaithfulWithSubstitutions, report.FidelityStatus);

        report.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "native-font-family-slot-exhausted",
            "word:font[FourthFamily]",
            "The standard font slots were exhausted and another mapped family was used."));
        Assert.Equal(PdfConversionFidelityStatus.FaithfulWithSubstitutions, report.FidelityStatus);

        report.Add(new PdfConversionWarning(
            "OfficeIMO.PowerPoint.Pdf",
            "font-family-substitution",
            "powerpoint:slide[2]/shape[1]",
            "A required presentation font substitution failed.",
            OfficeDiagnosticSeverity.Error));
        Assert.True(report.HasErrors);
        Assert.Equal(PdfConversionFidelityStatus.Degraded, report.FidelityStatus);
    }

    [Fact]
    public void PdfConversionReport_ClassifiesNonSubstitutionLossAsDegraded() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Word.Pdf",
            "UnsupportedComplexScriptShaping",
            "word:paragraph[1]",
            "Complex-script shaping is unavailable."));
        Assert.Equal(PdfConversionFidelityStatus.Degraded, report.FidelityStatus);
    }

    [Fact]
    public void PdfConversionReport_RequireNoWarningsReturnsReportWhenClean() {
        var report = new PdfConversionReport();

        PdfConversionReport returned = report.RequireNoWarnings();

        Assert.Same(report, returned);
        Assert.Same(report, report.RequireNoErrorWarnings());
        Assert.False(report.HasErrors);
    }

    [Fact]
    public void PdfConversionReport_RequireNoWarningsFailsOnAnySeverity() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Tests",
            "DecorativeFallback",
            "test",
            "Decorative content was simplified.",
            OfficeDiagnosticSeverity.Information));

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => report.RequireNoWarnings());

        Assert.Contains("PDF conversion produced warnings.", exception.Message, StringComparison.Ordinal);
        Assert.Contains("DecorativeFallback", exception.Message, StringComparison.Ordinal);
        Assert.False(report.HasErrors);
        Assert.Same(report, report.RequireNoErrorWarnings());
    }

    [Fact]
    public void PdfConversionReport_RequireNoErrorWarningsFailsOnlyOnErrors() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Tests",
            "FormulaValueMissing",
            "test",
            "Formula value was unavailable.",
            OfficeDiagnosticSeverity.Error));

        Assert.True(report.HasErrors);
        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => report.RequireNoErrorWarnings());

        Assert.Contains("PDF conversion produced error warnings.", exception.Message, StringComparison.Ordinal);
        Assert.Contains("FormulaValueMissing", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_SummaryUsesCapturedConversionReportSnapshot() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Html.Pdf",
            "stylesheet-resource-rejected-by-policy",
            "html:head/link[1]",
            "Stylesheet was blocked by the configured resource policy."));

        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Summary snapshot proof")),
            report);

        report.Clear();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Tests",
            "LaterWarning",
            "test",
            "This warning belongs to a later conversion."));

        PdfConversionReportSummary summary = result.Summary;

        Assert.Equal(1, summary.TotalCount);
        Assert.Equal(1, summary.WarningCount);
        Assert.Equal(1, summary.ConverterCounts["OfficeIMO.Html.Pdf"]);
        Assert.Equal(1, summary.CodeCounts["stylesheet-resource-rejected-by-policy"]);
        Assert.False(summary.CodeCounts.ContainsKey("LaterWarning"));
        Assert.Contains("Summary snapshot proof", PdfReadDocument.Open(result.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_WithDocumentRefreshesFromOriginalConversionReport() {
        var report = new PdfConversionReport();
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Refresh source proof")),
            report);

        PdfDocumentConversionResult processed = result.WithValue(result.Value.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Processed refresh source proof" })));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Tests",
            "SaveTimeWarning",
            "save:document",
            "Warning emitted after post-processing."));

        processed.ToBytes();

        PdfConversionWarning warning = Assert.Single(processed.Warnings);
        Assert.Equal("SaveTimeWarning", warning.Code);
        Assert.DoesNotContain(result.Warnings, item => item.Code == "SaveTimeWarning");
    }

    [Fact]
    public void PdfDocumentConversionResult_SaveAppendsOnlyNewLinkedSourceWarningsInOrder() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning("OfficeIMO.Tests", "Existing", "cell:A1", "Text was clipped."));
        PdfDocumentConversionResult result = new PdfDocumentConversionResult(
                PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Linked refresh proof")),
                report)
            .WithAdditionalWarnings(new[] { new PdfConversionWarning("OfficeIMO.Adapter", "Projected", "sheet:1", "Adapter note.") });
        Assert.Equal(new[] { "Projected", "Existing" }, result.Warnings.Select(warning => warning.Code));

        report.Add(new PdfConversionWarning("OfficeIMO.Tests", "Existing", "cell:A1", "Text was clipped."));
        report.Add(new PdfConversionWarning("OfficeIMO.Tests", "Existing", "cell:A1", "Text was clipped.", OfficeDiagnosticSeverity.Error));
        report.Add(new PdfConversionWarning("OfficeIMO.Other", "Existing", "cell:A1", "Text was clipped."));
        report.Add(new PdfConversionWarning("OfficeIMO.Tests", "SaveTime", "cell:B2", "Text was clipped."));
        report.Add(new PdfConversionWarning("OfficeIMO.Tests", "SaveTime", "cell:B2", "Text was clipped."));

        result.ToBytes();

        Assert.Equal(
            new[] {
                "OfficeIMO.Adapter|Projected|Warning",
                "OfficeIMO.Tests|Existing|Warning",
                "OfficeIMO.Tests|Existing|Error",
                "OfficeIMO.Other|Existing|Warning",
                "OfficeIMO.Tests|SaveTime|Warning"
            },
            result.Warnings.Select(warning => warning.Converter + "|" + warning.Code + "|" + warning.Severity));
    }

    [Fact]
    public void PdfDocumentConversionResult_FailedSerializationPreservesRecordedDiagnostics() {
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Tests");
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("مرحبا")),
            report);

        Assert.ThrowsAny<ArgumentException>(() => result.ToBytes());

        Assert.Contains(result.Warnings, warning =>
            warning.Code == "unsupported-bidirectional-text-layout" &&
            warning.Converter == "OfficeIMO.Tests");
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "unsupported-complex-script-shaping" &&
            warning.Converter == "OfficeIMO.Tests");
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesTextWarningsAndProcessedDocument() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Markdown.Pdf",
            "AcceptedTableSimplification",
            "markdown:table[1]",
            "Table border details were simplified."));

        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Conversion proof text")),
            report);

        PdfDocumentConversionResult processed = result.Process(document => document.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Proof metadata" })));
        PdfConversionProofReport proof = processed.AssessProof(new PdfConversionProofOptions()
            .RequireTextMarkers("Conversion proof text")
            .RequireWarningCodes("AcceptedTableSimplification")
            .RequireWarningSources("markdown:table[1]")
            .RequireNoErrors());

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Empty(proof.Issues);
        Assert.NotNull(proof.DocumentInfo);
        Assert.Equal("Proof metadata", proof.DocumentInfo!.Metadata.Title);
        Assert.Contains("Conversion proof text", proof.ExtractedText, StringComparison.Ordinal);
        Assert.Equal(1, proof.WarningSummary.TotalCount);
        Assert.Equal(1, proof.WarningSummary.CodeCounts["AcceptedTableSimplification"]);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesArtifactHash() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Artifact hash proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireTextMarkers("Artifact hash proof"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.True(proof.ArtifactByteCount > 0);
        Assert.Equal(64, proof.ArtifactSha256.Length);
        Assert.Matches("^[0-9a-f]{64}$", proof.ArtifactSha256);

        PdfConversionProofReport pinnedProof = result.AssessProof(new PdfConversionProofOptions()
            .RequireArtifactSha256(proof.ArtifactSha256));

        Assert.True(pinnedProof.IsSatisfied, pinnedProof.Summary);
        Assert.Equal(proof.ArtifactSha256, pinnedProof.ArtifactSha256);
        Assert.Equal(proof.ArtifactByteCount, pinnedProof.ArtifactByteCount);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesAndCanRejectSourceStageLoss() {
        var result = new PdfDocumentConversionResult(
                PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Source loss proof")),
                new PdfConversionReport())
            .WithSourceConversionReport(new LossySourceConversionReport());

        PdfConversionProofReport observed = result.AssessProof();
        PdfConversionProofReport required = result.AssessProof(
            new PdfConversionProofOptions { LossPolicy = OfficeLossPolicy.Fail });

        Assert.True(observed.IsSatisfied, observed.Summary);
        Assert.True(observed.HasLoss);
        Assert.Contains("possible content loss", observed.Summary, StringComparison.Ordinal);
        Assert.False(required.IsSatisfied);
        Assert.True(required.HasLoss);
        PdfConversionProofIssue issue = Assert.Single(
            required.Issues,
            item => item.Feature == "ConversionLoss");
        Assert.Equal(nameof(LossySourceConversionReport), issue.Actual);
    }

    [Fact]
    public void PdfDocumentConversionResult_PreservesTypedLossAcrossComposedStages() {
        var pdfReport = new PdfConversionReport();
        pdfReport.Add(new PdfConversionWarning(
            "OfficeIMO.Pdf.Tests",
            "TEST_PDF_APPROXIMATION",
            "pdf:page[1]",
            "The PDF stage approximated content."));
        var result = new PdfDocumentConversionResult(
                PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Typed loss proof")),
                pdfReport)
            .WithSourceConversionReport(new LossySourceConversionReport());

        Assert.Collection(
            result.Diagnostics,
            diagnostic => {
                Assert.Equal("TEST_SOURCE_OMISSION", diagnostic.Code);
                Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
            },
            diagnostic => {
                Assert.Equal("TEST_PDF_APPROXIMATION", diagnostic.Code);
                Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
            });
    }

    [Fact]
    public void PdfDocumentConversionResult_SaveLosslessRejectsBeforeWriting() {
        var result = new PdfDocumentConversionResult(
                PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Reject before publication")),
                new PdfConversionReport())
            .WithSourceConversionReport(new LossySourceConversionReport());
        using var destination = new MemoryStream();

        InvalidOperationException exception = Assert.ThrowsAny<InvalidOperationException>(() => result.Save(destination, failOnLoss: true));

        Assert.Contains("source stage is lossy", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0L, destination.Length);
    }

    [Fact]
    public void PdfDocumentConversionResult_LosslessProofCapturesSerializationDiagnostics() {
        var report = new PdfConversionReport();
        var pdfOptions = new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Tests");
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create(pdfOptions).Paragraph(paragraph => paragraph.AddText("مرحبا")),
            report);
        var proofOptions = new PdfConversionProofOptions {
            RequireReadablePdf = false,
            IncludeArtifactHash = false,
            LossPolicy = OfficeLossPolicy.Fail
        };

        PdfConversionProofReport proof = result.AssessProof(proofOptions);

        Assert.False(proof.IsSatisfied);
        Assert.True(proof.HasLoss);
        Assert.Contains(proof.Issues, issue => issue.Feature == "SaveDiagnostics");
        Assert.Contains(proof.Issues, issue => issue.Feature == "ConversionLoss");
        Assert.Contains(result.Warnings, warning =>
            warning.Code == "unsupported-bidirectional-text-layout");
    }

    [Fact]
    public void PdfDocumentConversionResult_StrictStreamOutputRejectsSerializationLossBeforePublication() {
        using var destination = new MemoryStream(new byte[] { 7, 8, 9 }, writable: true);
        byte[] original = destination.ToArray();
        PdfDocumentConversionResult result = CreateSerializationLossResult();

        InvalidOperationException exception = Assert.ThrowsAny<InvalidOperationException>(() =>
            result.Save(destination, failOnLoss: true));

        Assert.Contains("loss", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(original, destination.ToArray());
    }

    [Fact]
    public async Task PdfDocumentConversionResult_StrictAsyncFileOutputRejectsSerializationLossBeforePublication() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        byte[] original = { 7, 8, 9 };
        File.WriteAllBytes(path, original);
        try {
            PdfDocumentConversionResult result = CreateSerializationLossResult();

            InvalidOperationException exception = await Assert.ThrowsAnyAsync<InvalidOperationException>(() =>
                result.SaveAsync(path, failOnLoss: true));

            Assert.Contains("loss", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void PdfDocumentConversionResult_StrictByteOutputRejectsSerializationLoss() {
        PdfDocumentConversionResult result = CreateSerializationLossResult();

        InvalidOperationException exception = Assert.ThrowsAny<InvalidOperationException>(() => result.ToBytes(failOnLoss: true));

        Assert.Contains("loss", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(result.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
    }

    private static PdfDocumentConversionResult CreateSerializationLossResult() {
        var report = new PdfConversionReport();
        byte[] fontData = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Typography",
            "NotoSansArabic-Regular.ttf"));
        var options = new PdfCreateOptions()
            .ReportDiagnosticsTo(report, "OfficeIMO.Tests")
            .TextShapingMode(PdfTextShapingMode.UnicodeScalar)
            .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "OfficeIMO Strict Arabic");
        return new PdfDocumentConversionResult(
            PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("مرحبا")),
            report);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesRequiredPageCount() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create()
                .Paragraph(paragraph => paragraph.AddText("First page proof"))
                .PageBreak()
                .Paragraph(paragraph => paragraph.AddText("Second page proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequirePageCount(2)
            .RequireTextMarkers("First page proof", "Second page proof"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Equal(2, proof.DocumentInfo!.PageCount);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesRequiredPageSize() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(240)) }
                })
                .Paragraph(paragraph => paragraph.AddText("Page geometry proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequirePageSize(320, 240)
            .RequireLogicalSignals("page-geometry"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Equal(320, proof.DocumentInfo!.Pages[0].Width);
        Assert.Equal(240, proof.DocumentInfo.Pages[0].Height);
        Assert.Contains("page-geometry", proof.LogicalSignals);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesRequiredMetadata() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create()
                .WithInfo(
                    title: "Metadata proof title",
                    author: "OfficeIMO",
                    subject: "PDF proof contract",
                    keywords: "pdf, metadata, proof")
                .Paragraph(paragraph => paragraph.AddText("Metadata proof body")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireMetadata(
                title: "Metadata proof title",
                author: "OfficeIMO",
                subject: "PDF proof contract",
                keywords: "pdf, metadata, proof")
            .RequireLogicalSignals("metadata", "document-metadata"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Equal("Metadata proof title", proof.DocumentInfo!.Metadata.Title);
        Assert.Equal("OfficeIMO", proof.DocumentInfo.Metadata.Author);
        Assert.Equal("PDF proof contract", proof.DocumentInfo.Metadata.Subject);
        Assert.Equal("pdf, metadata, proof", proof.DocumentInfo.Metadata.Keywords);
        Assert.Contains("metadata", proof.LogicalSignals);
        Assert.Contains("document-metadata", proof.LogicalSignals);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsPageCountMismatch() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Single page proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequirePageCount(2));

        Assert.False(proof.IsSatisfied);
        PdfConversionProofIssue issue = Assert.Single(proof.Issues, item => item.Feature == "PageCount");
        Assert.Equal("2", issue.Expected);
        Assert.Equal("1", issue.Actual);
        Assert.Contains("PageCount", proof.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsPageSizeMismatch() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(240)) }
                })
                .Paragraph(paragraph => paragraph.AddText("Page size mismatch proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequirePageSize(320, 260));

        Assert.False(proof.IsSatisfied);
        PdfConversionProofIssue issue = Assert.Single(proof.Issues, item => item.Feature == "PageSize");
        Assert.Equal("320x260", issue.Expected);
        Assert.Equal("page 1 320x240", issue.Actual);
        Assert.Contains("PageSize", proof.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsMetadataMismatch() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create()
                .WithInfo(title: "Actual proof title", author: "OfficeIMO")
                .Paragraph(paragraph => paragraph.AddText("Metadata mismatch proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireMetadata(title: "Expected proof title"));

        Assert.False(proof.IsSatisfied);
        PdfConversionProofIssue issue = Assert.Single(proof.Issues, item => item.Feature == "Metadata.Title");
        Assert.Equal("Expected proof title", issue.Expected);
        Assert.Equal("Actual proof title", issue.Actual);
        Assert.Contains("Metadata.Title", proof.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsArtifactHashMismatch() {
        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Artifact mismatch proof")),
            new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireArtifactSha256(new string('0', 64)));

        Assert.False(proof.IsSatisfied);
        PdfConversionProofIssue issue = Assert.Single(proof.Issues, item => item.Feature == "ArtifactSha256");
        Assert.Equal(new string('0', 64), issue.Expected);
        Assert.Equal(proof.ArtifactSha256, issue.Actual);
        Assert.Contains("ArtifactSha256", proof.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofAcceptsDeclaredWarningCodes() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Html.Pdf",
            "stylesheet-resource-rejected-by-policy",
            "html:head/link[1]",
            "Stylesheet was blocked by the configured resource policy."));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Html.Pdf",
            "unsupported-css-declaration",
            "html:style[1]",
            "CSS declaration was ignored."));

        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Accepted degradation proof")),
            report);

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireTextMarkers("Accepted degradation proof")
            .RequireWarningCodes("stylesheet-resource-rejected-by-policy", "unsupported-css-declaration")
            .AcceptWarningCodes("stylesheet-resource-rejected-by-policy", "unsupported-css-declaration")
            .RequireNoUnexpectedWarningCodes());

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Empty(proof.Issues);
        Assert.Equal(2, proof.WarningSummary.TotalCount);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsUnexpectedWarningCodes() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.PowerPoint.Pdf",
            "AcceptedMediaPlaceholder",
            "slide:1/media[1]",
            "Media placeholder was represented as a poster frame."));
        report.Add(new PdfConversionWarning(
            "OfficeIMO.PowerPoint.Pdf",
            "UnexpectedSmartArtFallback",
            "slide:1/smartArt[1]",
            "SmartArt fallback was not declared by the proof contract."));

        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Unexpected warning proof")),
            report);

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .AcceptWarningCodes("AcceptedMediaPlaceholder")
            .RequireNoUnexpectedWarningCodes());

        Assert.False(proof.IsSatisfied);
        PdfConversionProofIssue issue = Assert.Single(proof.Issues, item => item.Feature == "UnexpectedWarningCode");
        Assert.Equal("UnexpectedSmartArtFallback", issue.Actual);
        Assert.Contains("UnexpectedSmartArtFallback", proof.Summary, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesLogicalSignals() {
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions {
            CreateOutlineFromHeadings = true,
            IncludePageLabels = true,
            PageNumberStyle = PdfPageNumberStyle.UpperRoman,
            PageNumberStart = 3,
            PageLabelPrefix = "A-",
            ViewerPreferences = new PdfViewerPreferencesOptions {
                DisplayDocTitle = true,
                HideToolbar = true
            }
        };
        PdfDocument document = PdfDocument.Create(options)
            .PdfAIdentification(3, "B")
            .ConfigurePdfUaGroundwork("en-GB")
            .WithInfo(title: "Logical proof metadata", author: "OfficeIMO", subject: "PDF proof contract", keywords: "pdf, metadata, proof")
            .Language("en-GB")
            .CatalogView(PdfCatalogPageMode.UseOutlines, PdfCatalogPageLayout.SinglePage)
            .OpenAction(1, 640D, PdfOpenActionDestinationMode.FitHorizontal)
            .SrgbOutputIntent()
            .AttachFile("proof.xml", new byte[] { 60, 112, 114, 111, 111, 102, 32, 47, 62 }, "application/xml", PdfAssociatedFileRelationship.Data, "Proof XML")
            .Bookmark("LogicalAnchor")
            .H1("Logical proof heading")
            .Paragraph(paragraph => {
                paragraph.AddText("Logical proof body with ");
                paragraph.AddLink("support link", "https://evotec.xyz/support");
            })
            .TextField("Customer.Name", value: "Ada")
            .Table(new[] {
                new[] { "Metric", "Value" },
                new[] { "Quality", "Premium" }
            });
        var result = new PdfDocumentConversionResult(document, report);

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireTextMarkers("Logical proof heading", "Premium")
            .RequireOutlineTitles("Logical proof heading")
            .RequireLinkUris("https://evotec.xyz/support")
            .RequireFormFieldNames("Customer.Name")
            .RequireNamedDestinationNames("LogicalAnchor")
            .RequirePageLabelRange(1, PdfPageNumberStyle.UpperRoman, 3, "A-")
            .RequireAttachmentFileNames("proof.xml")
            .RequireOutputIntentSubtypes("GTS_PDFA1")
            .RequireOutputConditionIdentifiers(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier)
            .RequireCatalogLanguage("en-GB")
            .RequireCatalogView(PdfCatalogPageMode.UseOutlines, PdfCatalogPageLayout.SinglePage)
            .RequireOpenAction(1, PdfOpenActionDestinationMode.FitHorizontal)
            .RequireViewerPreference("DisplayDocTitle", true)
            .RequireViewerPreference("HideToolbar", true)
            .RequireXmpMetadata(
                title: "Logical proof metadata",
                creator: "OfficeIMO",
                producer: "OfficeIMO.Pdf",
                keywords: "pdf, metadata, proof")
            .RequireXmpSubjects("pdf", "metadata", "proof")
            .RequireXmpPdfAIdentification(3, "B")
            .RequireXmpPdfUaIdentification(1)
            .RequireTaggedStructureTypes("Document", "H1", "P")
            .RequireTaggedStructureElementCountAtLeast(3)
            .RequireTaggedMarkedContentReferencesAtLeast(1)
            .RequireLogicalSignals("page-count", "page-geometry", "metadata", "text", "headings", "outlines", "links", "form-fields", "tables", "named-destinations", "page-labels", "attachments", "output-intents", "catalog-view", "open-action", "viewer-preferences", "xmp", "tagged-content"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.NotNull(proof.LogicalDocument);
        Assert.Contains(proof.DocumentInfo!.Bookmarks, outline => outline.Title == "Logical proof heading");
        Assert.Contains("https://evotec.xyz/support", proof.DocumentInfo.LinkUris);
        Assert.Contains("Customer.Name", proof.DocumentInfo.FormFieldNames);
        Assert.Contains("LogicalAnchor", proof.DocumentInfo.NamedDestinationNames);
        Assert.Contains("proof.xml", proof.DocumentInfo.AttachmentFileNames);
        Assert.Contains("GTS_PDFA1", proof.DocumentInfo.OutputIntentSubtypes);
        Assert.Contains(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier, proof.DocumentInfo.OutputConditionIdentifiers);
        Assert.Equal("en-GB", proof.DocumentInfo.CatalogLanguage);
        Assert.Equal("UseOutlines", proof.DocumentInfo.CatalogPageMode);
        Assert.Equal("SinglePage", proof.DocumentInfo.CatalogPageLayout);
        Assert.Equal(1, proof.DocumentInfo.OpenAction!.PageNumber);
        Assert.Equal(PdfOpenActionDestinationMode.FitHorizontal, proof.DocumentInfo.OpenAction.DestinationMode);
        Assert.True(proof.DocumentInfo.ViewerPreferences!.GetBoolean("DisplayDocTitle"));
        Assert.True(proof.DocumentInfo.ViewerPreferences.GetBoolean("HideToolbar"));
        Assert.Equal("Logical proof metadata", proof.DocumentInfo.XmpMetadata!.Title);
        Assert.Equal("OfficeIMO", proof.DocumentInfo.XmpMetadata.Creator);
        Assert.Contains("metadata", proof.DocumentInfo.XmpMetadata.Subjects);
        Assert.Equal(3, proof.DocumentInfo.XmpMetadata.PdfAPart);
        Assert.Equal("B", proof.DocumentInfo.XmpMetadata.PdfAConformance);
        Assert.Equal(1, proof.DocumentInfo.XmpMetadata.PdfUaPart);
        Assert.Contains("Document", proof.DocumentInfo.TaggedContent!.StructureTypes);
        Assert.Contains("H1", proof.DocumentInfo.TaggedContent.StructureTypes);
        Assert.Contains("P", proof.DocumentInfo.TaggedContent.StructureTypes);
        Assert.True(proof.DocumentInfo.TaggedContent.StructureElementCount >= 3);
        Assert.True(proof.DocumentInfo.TaggedContent.MarkedContentReferenceCount >= 1);
        PdfPageLabel label = Assert.Single(proof.DocumentInfo.PageLabels);
        Assert.Equal(1, label.StartPageNumber);
        Assert.Equal("R", label.Style);
        Assert.Equal("A-", label.Prefix);
        Assert.Equal(3, label.StartNumber);
        Assert.Contains("page-geometry", proof.LogicalSignals);
        Assert.Contains("metadata", proof.LogicalSignals);
        Assert.Contains("headings", proof.LogicalSignals);
        Assert.Contains("outlines", proof.LogicalSignals);
        Assert.Contains("links", proof.LogicalSignals);
        Assert.Contains("form-fields", proof.LogicalSignals);
        Assert.Contains("tables", proof.LogicalSignals);
        Assert.Contains("named-destinations", proof.LogicalSignals);
        Assert.Contains("page-labels", proof.LogicalSignals);
        Assert.Contains("attachments", proof.LogicalSignals);
        Assert.Contains("output-intents", proof.LogicalSignals);
        Assert.Contains("catalog-view", proof.LogicalSignals);
        Assert.Contains("open-action", proof.LogicalSignals);
        Assert.Contains("viewer-preferences", proof.LogicalSignals);
        Assert.Contains("xmp", proof.LogicalSignals);
        Assert.Contains("tagged-content", proof.LogicalSignals);
        Assert.NotEmpty(proof.LogicalDocument!.Bookmarks);
        Assert.NotEmpty(proof.LogicalDocument.Links);
        Assert.NotEmpty(proof.LogicalDocument.FormFields);
        Assert.NotEmpty(proof.LogicalDocument.Tables);
        Assert.NotEmpty(proof.LogicalDocument.NamedDestinations);
        Assert.NotEmpty(proof.LogicalDocument.PageLabels);
        Assert.NotEmpty(proof.LogicalDocument.Attachments);
        Assert.NotEmpty(proof.LogicalDocument.OutputIntents);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofCapturesOptionalContentLayers() {
        PdfDocument document = PdfDocument.Load(PdfOptionalContentSupport.BuildOptionalContentMetadataPdf());
        var result = new PdfDocumentConversionResult(document, new PdfConversionReport());

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireOptionalContentGroupCountAtLeast(2)
            .RequireOptionalContentGroupNames("Print layer", "Hidden layer")
            .RequireOptionalContentDefaultConfiguration("Default layers", "OfficeIMO fixture", "ON")
            .RequireOptionalContentVisibleGroupNames("Print layer")
            .RequireOptionalContentHiddenGroupNames("Hidden layer")
            .RequireOptionalContentLockedGroupNames("Hidden layer")
            .RequireOptionalContentOrderedGroupNames("Print layer", "Hidden layer")
            .RequireLogicalSignals("optional-content", "layers"));

        Assert.True(proof.IsSatisfied, proof.Summary);
        Assert.Equal(2, proof.DocumentInfo!.OptionalContentGroupCount);
        Assert.Equal(new[] { "Print layer", "Hidden layer" }, proof.DocumentInfo.OptionalContentGroupNames);
        Assert.Equal("Default layers", proof.DocumentInfo.OptionalContent!.DefaultConfigurationName);
        Assert.Equal("OfficeIMO fixture", proof.DocumentInfo.OptionalContent.DefaultConfigurationCreator);
        Assert.Equal("ON", proof.DocumentInfo.OptionalContent.BaseState);
        PdfOptionalContentGroup printLayer = Assert.Single(proof.DocumentInfo.GetOptionalContentGroupsByName("Print layer"));
        Assert.True(printLayer.IsInitiallyVisible);
        Assert.False(printLayer.IsLocked);
        PdfOptionalContentGroup hiddenLayer = Assert.Single(proof.DocumentInfo.GetOptionalContentGroupsByName("Hidden layer"));
        Assert.False(hiddenLayer.IsInitiallyVisible);
        Assert.True(hiddenLayer.IsLocked);
        Assert.Contains("optional-content", proof.LogicalSignals);
        Assert.Contains("layers", proof.LogicalSignals);
    }

    [Fact]
    public void PdfDocumentConversionResult_AssessProofReportsMissingEvidenceAndErrorWarnings() {
        var report = new PdfConversionReport();
        report.Add(new PdfConversionWarning(
            "OfficeIMO.Excel.Pdf",
            "FormulaValueMissing",
            "sheet:Summary!C4",
            "Formula value was unavailable.",
            OfficeDiagnosticSeverity.Error));

        var result = new PdfDocumentConversionResult(
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Available proof text")),
            report);

        PdfConversionProofReport proof = result.AssessProof(new PdfConversionProofOptions()
            .RequireTextMarkers("Missing proof text")
            .RequireLogicalSignals("links")
            .RequireOutlineTitles("Missing outline")
            .RequireLinkUris("https://evotec.xyz/missing")
            .RequireFormFieldNames("Missing.Field")
            .RequireNamedDestinationNames("MissingAnchor")
            .RequirePageLabelRange(1, PdfPageNumberStyle.LowerRoman, 1, "front-")
            .RequireAttachmentFileNames("missing.xml")
            .RequireOutputIntentSubtypes("GTS_PDFA1")
            .RequireOutputConditionIdentifiers(PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier)
            .RequireOptionalContentGroupCountAtLeast(1)
            .RequireOptionalContentGroupNames("Missing layer")
            .RequireOptionalContentDefaultConfiguration("Missing layers", "OfficeIMO fixture", "ON")
            .RequireOptionalContentVisibleGroupNames("Visible layer")
            .RequireOptionalContentHiddenGroupNames("Hidden layer")
            .RequireOptionalContentLockedGroupNames("Locked layer")
            .RequireOptionalContentOrderedGroupNames("Ordered layer")
            .RequireCatalogLanguage("en-GB")
            .RequireCatalogView(PdfCatalogPageMode.UseOutlines, PdfCatalogPageLayout.SinglePage)
            .RequireOpenAction(1, PdfOpenActionDestinationMode.FitHorizontal)
            .RequireViewerPreference("DisplayDocTitle", true)
            .RequireXmpMetadata(title: "Missing XMP title", creator: "OfficeIMO", producer: "OfficeIMO.Pdf")
            .RequireXmpSubjects("missing-subject")
            .RequireXmpPdfAIdentification(3, "B")
            .RequireXmpPdfUaIdentification(1)
            .RequireTaggedStructureTypes("Document")
            .RequireTaggedStructureElementCountAtLeast(1)
            .RequireTaggedMarkedContentReferencesAtLeast(1)
            .RequireWarningCodes("ExpectedWarning")
            .RequireWarningSources("sheet:Missing!A1")
            .RequireNoErrors());

        Assert.False(proof.IsSatisfied);
        Assert.Contains(proof.Issues, issue => issue.Feature == "TextMarker" && issue.Expected == "Missing proof text");
        Assert.Contains(proof.Issues, issue => issue.Feature == "LogicalSignal" && issue.Expected == "links");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OutlineTitle" && issue.Expected == "Missing outline");
        Assert.Contains(proof.Issues, issue => issue.Feature == "LinkUri" && issue.Expected == "https://evotec.xyz/missing");
        Assert.Contains(proof.Issues, issue => issue.Feature == "FormFieldName" && issue.Expected == "Missing.Field");
        Assert.Contains(proof.Issues, issue => issue.Feature == "NamedDestination" && issue.Expected == "MissingAnchor");
        Assert.Contains(proof.Issues, issue => issue.Feature == "PageLabel" && issue.Expected == "page 1 r start 1 prefix front-");
        Assert.Contains(proof.Issues, issue => issue.Feature == "AttachmentFileName" && issue.Expected == "missing.xml");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OutputIntentSubtype" && issue.Expected == "GTS_PDFA1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OutputConditionIdentifier" && issue.Expected == PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier);
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.GroupCount" && issue.Expected == "at least 1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.GroupName" && issue.Expected == "Missing layer");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.DefaultConfigurationName" && issue.Expected == "Missing layers");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.DefaultConfigurationCreator" && issue.Expected == "OfficeIMO fixture");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.BaseState" && issue.Expected == "ON");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.VisibleGroupName" && issue.Expected == "Visible layer");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.HiddenGroupName" && issue.Expected == "Hidden layer");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.LockedGroupName" && issue.Expected == "Locked layer");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OptionalContent.OrderedGroupName" && issue.Expected == "Ordered layer");
        Assert.Contains(proof.Issues, issue => issue.Feature == "CatalogLanguage" && issue.Expected == "en-GB");
        Assert.Contains(proof.Issues, issue => issue.Feature == "CatalogPageMode" && issue.Expected == "UseOutlines");
        Assert.Contains(proof.Issues, issue => issue.Feature == "CatalogPageLayout" && issue.Expected == "SinglePage");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OpenAction.PageNumber" && issue.Expected == "1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "OpenAction.DestinationMode" && issue.Expected == "FitHorizontal");
        Assert.Contains(proof.Issues, issue => issue.Feature == "ViewerPreference.DisplayDocTitle" && issue.Expected == "true");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.Title" && issue.Expected == "Missing XMP title");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.Creator" && issue.Expected == "OfficeIMO");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.Producer" && issue.Expected == "OfficeIMO.Pdf");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.Subject" && issue.Expected == "missing-subject");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.PdfAPart" && issue.Expected == "3");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.PdfAConformance" && issue.Expected == "B");
        Assert.Contains(proof.Issues, issue => issue.Feature == "Xmp.PdfUaPart" && issue.Expected == "1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "TaggedContent.StructureType" && issue.Expected == "Document");
        Assert.Contains(proof.Issues, issue => issue.Feature == "TaggedContent.StructureElementCount" && issue.Expected == "at least 1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "TaggedContent.MarkedContentReferenceCount" && issue.Expected == "at least 1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "WarningCode" && issue.Expected == "ExpectedWarning");
        Assert.Contains(proof.Issues, issue => issue.Feature == "WarningSource" && issue.Expected == "sheet:Missing!A1");
        Assert.Contains(proof.Issues, issue => issue.Feature == "WarningSeverity" && issue.Actual == "1");
        Assert.Contains("PDF conversion proof failed", proof.Summary, StringComparison.Ordinal);
        Assert.Throws<InvalidOperationException>(() => result.AssertProof(new PdfConversionProofOptions().RequireTextMarkers("Missing proof text")));
    }

    private sealed class LossySourceConversionReport : OfficeConversionReport {
        protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
        private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; } = new[] {
            new global::OfficeIMO.OfficeDiagnostic(
                "TEST_SOURCE_OMISSION",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                "The test source omitted content.",
                null,
                "OfficeIMO.Pdf.Tests",
                OfficeConversionLossKind.Omission)
        };

        public override bool HasLoss => true;

        protected override OfficeConversionException CreateLossException() =>
            new OfficeConversionException("The test source stage is lossy.", this);

    }
}
