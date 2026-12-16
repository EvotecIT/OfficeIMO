using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailDiagnosticFidelityContracts {
    [Theory]
    [InlineData(OfficeDiagnosticSeverity.Information)]
    [InlineData(OfficeDiagnosticSeverity.Warning)]
    public void UnassessedDiagnosticsRemainUnassessedAndFailStrictAcceptance(OfficeDiagnosticSeverity severity) {
        var simple = new EmailDiagnostic("source-rendering", "Fidelity was not assessed.", severity,
            "body", OfficeConversionLossKind.Unassessed);
        var actionable = CreateActionable(severity, EmailDiagnosticDisposition.Observed,
            OfficeConversionLossKind.Unassessed);
        var report = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.Eml,
            new[] { simple, actionable });

        Assert.Equal(OfficeConversionLossKind.Unassessed, simple.LossKind);
        Assert.Equal(OfficeConversionLossKind.Unassessed, actionable.LossKind);
        Assert.All(report.Diagnostics, diagnostic =>
            Assert.Equal(OfficeConversionLossKind.Unassessed, diagnostic.LossKind));
        Assert.True(report.HasLoss);
        Assert.True(report.CanWrite);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(OfficeDiagnosticSeverity.Error, EmailDiagnosticDisposition.Observed)]
    [InlineData(OfficeDiagnosticSeverity.Information, EmailDiagnosticDisposition.Stopped)]
    public void ErrorOrStoppedProcessingStillRequiresFailureClassification(
        OfficeDiagnosticSeverity severity, EmailDiagnosticDisposition disposition) {
        EmailDiagnostic diagnostic = CreateActionable(severity, disposition, OfficeConversionLossKind.Unassessed);
        var report = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.Eml, new[] { diagnostic });

        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        Assert.False(report.CanWrite);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(999)]
    public void BothConstructorsRejectUndefinedFidelityCategories(int value) {
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailDiagnostic("source-rendering", "Invalid category.",
            OfficeDiagnosticSeverity.Information, "body", (OfficeConversionLossKind)value));
        Assert.Throws<ArgumentOutOfRangeException>(() => CreateActionable(OfficeDiagnosticSeverity.Information,
            EmailDiagnosticDisposition.Observed, (OfficeConversionLossKind)value));
    }

    private static EmailDiagnostic CreateActionable(OfficeDiagnosticSeverity severity,
        EmailDiagnosticDisposition disposition, OfficeConversionLossKind lossKind) =>
        new("source-rendering", "Fidelity was not assessed.", severity, "body", "conversion", null, null,
            null, null, disposition, EmailDataLossRisk.None, "Assess fidelity before strict acceptance.",
            isRetryable: false, lossKind: lossKind);
}
