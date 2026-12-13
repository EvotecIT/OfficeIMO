using System.Reflection;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Legacy;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Word.Legacy;

namespace OfficeIMO.LegacyImport.Tests;

public sealed class LegacyPublicApiContracts {
    [Fact]
    public void LegacyReportsAndResultsUseTheSharedLossContract() {
        Assert.True(typeof(OfficeConversionReport).IsAssignableFrom(typeof(LegacyImportReport)));
        Assert.NotNull(typeof(LegacyImportReport).GetMethod("ThrowIfLoss", Type.EmptyTypes));
        Assert.Null(typeof(LegacyImportReport).GetMethod("RequireStructuredNoLoss", Type.EmptyTypes));

        AssertImportResult(typeof(WordProcessorImportResult));
        AssertImportResult(typeof(SpreadsheetImportResult));
    }

    [Theory]
    [InlineData(OfficeCompatibilityState.Approximated, OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeCompatibilityState.Rasterized, OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeCompatibilityState.Dropped, OfficeConversionLossKind.Omission)]
    [InlineData(OfficeCompatibilityState.Blocked, OfficeConversionLossKind.Failure)]
    public void TypedFindingLossDrivesStrictLegacyPolicy(
        OfficeCompatibilityState state,
        OfficeConversionLossKind expectedLossKind) {
        var finding = new OfficeCompatibilityFinding(
            "LEGACY_TYPED_LOSS",
            "LegacyProjection",
            "The source feature requires a lossy projection.",
            state,
            representsLoss: false);
        var report = new LegacyImportReport(
            "legacy-test",
            LegacyImportQuality.Structured,
            new[] { finding });

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics);
        Assert.Equal(expectedLossKind, diagnostic.LossKind);
        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void LegacyDetectionAndImportSupportTheSameInputKinds() {
        AssertImporterInputMatrix(typeof(WordProcessorImporter));
        AssertImporterInputMatrix(typeof(SpreadsheetImporter));
        Assert.NotNull(typeof(OfficeDocumentReaderBuilderExcelExtensions)
            .GetMethod("AddExcelAndLegacyHandlers", BindingFlags.Public | BindingFlags.Static));
    }

    private static void AssertImportResult(Type resultType) {
        Assert.NotNull(resultType.GetProperty("Value"));
        Assert.NotNull(resultType.GetProperty("Report"));
        Assert.NotNull(resultType.GetProperty("HasLoss"));
        Assert.NotNull(resultType.GetMethod("RequireValue", Type.EmptyTypes));
        Assert.NotNull(resultType.GetMethod("ThrowIfLoss", Type.EmptyTypes));
        Assert.Null(resultType.GetProperty("Document"));
    }

    private static void AssertImporterInputMatrix(Type importerType) {
        MethodInfo[] methods = importerType.GetMethods(BindingFlags.Public | BindingFlags.Static);
        Type[] inputTypes = { typeof(string), typeof(Stream), typeof(byte[]) };
        foreach (Type inputType in inputTypes) {
            Assert.Contains(methods, method => HasFirstParameter(method, "Detect", inputType));
            Assert.Contains(methods, method => HasFirstParameter(method, "Import", inputType));
        }
    }

    private static bool HasFirstParameter(MethodInfo method, string name, Type parameterType) =>
        method.Name == name
        && method.GetParameters().FirstOrDefault()?.ParameterType == parameterType;
}
