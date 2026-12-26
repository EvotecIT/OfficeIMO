using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Tests;

public sealed class EmailStoreDiagnosticLossTests {
    [Theory]
    [InlineData(OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None, OfficeConversionLossKind.None)]
    [InlineData(OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.None, OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.None, OfficeConversionLossKind.Failure)]
    [InlineData(OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.Omission, OfficeConversionLossKind.Omission)]
    [InlineData(OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Unassessed, OfficeConversionLossKind.Unassessed)]
    [InlineData(OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Omission, OfficeConversionLossKind.Omission)]
    [InlineData(OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Approximation, OfficeConversionLossKind.Failure)]
    public void StoreFindingWithoutAStatedLossCountsByItsSeverity(OfficeDiagnosticSeverity severity,
        OfficeConversionLossKind stated, OfficeConversionLossKind expected) =>
        Assert.Equal(expected, EmailDiagnostic.ForStore("CODE", "Finding.", severity, lossKind: stated).LossKind);

    [Fact]
    public void WarningOfAMessageCountsAsLossOnlyForTheStoreThatHoldsIt() {
        var warning = new EmailDiagnostic("CODE", "Finding.", OfficeDiagnosticSeverity.Warning, "headers");

        EmailDiagnostic inStore = warning.InStore("item/1/headers");

        Assert.Equal(OfficeConversionLossKind.None, warning.LossKind);
        Assert.Equal((OfficeConversionLossKind.Approximation, "item/1/headers"), (inStore.LossKind, inStore.Location));
        Assert.Equal(OfficeConversionLossKind.None, inStore.AsMessageFinding().LossKind);
    }
}
