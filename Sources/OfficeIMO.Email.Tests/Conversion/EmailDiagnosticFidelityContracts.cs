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
        var report = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.Eml,
            new[] { simple });

        Assert.Equal(OfficeConversionLossKind.Unassessed, simple.LossKind);
        Assert.All(report.Diagnostics, diagnostic =>
            Assert.Equal(OfficeConversionLossKind.Unassessed, diagnostic.LossKind));
        Assert.True(report.HasLoss);
        Assert.True(report.CanWrite);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(999)]
    public void UndefinedFidelityCategoryIsRejected(int value) {
        Assert.Throws<ArgumentOutOfRangeException>(() => new EmailDiagnostic("source-rendering", "Invalid category.",
            OfficeDiagnosticSeverity.Information, "body", (OfficeConversionLossKind)value));
    }
}
