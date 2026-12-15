namespace OfficeIMO.DocBook.Tests;

/// <summary>A converted value with the report the conversion delivered through <c>OnReport</c>.</summary>
internal sealed class DocBookConverted<T> {
    internal DocBookConverted(T value, DocBookConversionReport report) { Value = value; Report = report; }
    public T Value { get; }
    public DocBookConversionReport Report { get; }
    public IReadOnlyList<OfficeDiagnostic> Diagnostics => Report.Diagnostics;
    public IReadOnlyList<DocBookDiagnostic> NativeDiagnostics => Report.NativeDiagnostics;
    public bool HasLoss => Report.HasLoss;
    public void ThrowIfLoss() => Report.ThrowIfLoss();
}

internal static class DocBookConversionCapture {
    internal static DocBookConverted<OfficeDocumentModel> ToOfficeDocumentModelWithReport(this DocBookDocument document,
        DocBookConversionOptions? options = null, CancellationToken cancellationToken = default) {
        DocBookConversionReport? report = null;
        DocBookConversionOptions effective = options?.Clone() ?? new DocBookConversionOptions();
        effective.OnReport = delivered => report = (DocBookConversionReport)delivered;
        OfficeDocumentModel value = document.ToOfficeDocumentModel(effective, cancellationToken);
        return new DocBookConverted<OfficeDocumentModel>(value, report!);
    }

    internal static DocBookConverted<DocBookDocument> ToDocBookWithReport(this OfficeDocumentModel model,
        DocBookConversionOptions? options = null, CancellationToken cancellationToken = default) {
        DocBookConversionReport? report = null;
        DocBookConversionOptions effective = options?.Clone() ?? new DocBookConversionOptions();
        effective.OnReport = delivered => report = (DocBookConversionReport)delivered;
        DocBookDocument value = model.ToDocBook(effective, cancellationToken);
        return new DocBookConverted<DocBookDocument>(value, report!);
    }
}
