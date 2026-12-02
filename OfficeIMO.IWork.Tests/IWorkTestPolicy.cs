using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

/// <summary>Explicit policies and assertions for tests that inspect qualified conversion limits.</summary>
internal static class IWorkTestPolicy {
    internal static void AssertStandardCellPaddingApproximation(IWorkConversionReport report) {
        IWorkDiagnostic padding = Assert.Single(report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "IWORK_NUMBERS_CELL_PADDING_APPROXIMATED");
        Assert.Equal(global::OfficeIMO.OfficeConversionLossKind.Approximation, padding.LossKind);
        Assert.DoesNotContain(report.NativeDiagnostics, diagnostic => diagnostic.Code == "IWORK_NUMBERS_CELL_PADDING_OMITTED");
    }

    internal static IWorkConversionOptions ForIncompletePreview(IWorkConversionOptions options) {
        IWorkConversionOptions preview = options.Clone();
        preview.RequireCompleteVisualCoverage = false;
        return preview;
    }
}
