namespace OfficeIMO.Opml.Tests;

/// <summary>A converted value with the report the conversion delivered through <c>OnReport</c>.</summary>
internal sealed class OpmlConverted<T> {
    internal OpmlConverted(T value, OpmlConversionReport report) { Value = value; Report = report; }
    public T Value { get; }
    public OpmlConversionReport Report { get; }
    public IReadOnlyList<OfficeDiagnostic> Diagnostics => Report.Diagnostics;
    public IReadOnlyList<OpmlDiagnostic> NativeDiagnostics => Report.NativeDiagnostics;
    public bool HasLoss => Report.HasLoss;
    public void ThrowIfLoss() => Report.ThrowIfLoss();
}

internal static class OpmlConversionCapture {
    internal static OpmlConverted<OfficeDocumentModel> ToOfficeDocumentModelWithReport(this OpmlDocument document,
        OpmlConversionOptions? options = null, CancellationToken cancellationToken = default) {
        OpmlConversionReport? report = null;
        OpmlConversionOptions effective = options?.Clone() ?? new OpmlConversionOptions();
        effective.OnReport = delivered => report = (OpmlConversionReport)delivered;
        OfficeDocumentModel value = document.ToOfficeDocumentModel(effective, cancellationToken);
        return new OpmlConverted<OfficeDocumentModel>(value, report!);
    }

    internal static OpmlConverted<OpmlDocument> ToOpmlWithReport(this OfficeDocumentModel model,
        OpmlConversionOptions? options = null, CancellationToken cancellationToken = default) {
        OpmlConversionReport? report = null;
        OpmlConversionOptions effective = options?.Clone() ?? new OpmlConversionOptions();
        effective.OnReport = delivered => report = (OpmlConversionReport)delivered;
        OpmlDocument value = model.ToOpml(effective, cancellationToken);
        return new OpmlConverted<OpmlDocument>(value, report!);
    }
}
