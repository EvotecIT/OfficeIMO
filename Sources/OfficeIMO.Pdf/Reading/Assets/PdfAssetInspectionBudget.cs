namespace OfficeIMO.Pdf;

/// <summary>Bounds the asset pass independently of the limits on parsing page content.</summary>
internal sealed class PdfAssetInspectionBudget {
    private readonly int _maximumWork;
    private readonly string _limitName;
    private long _used;

    internal PdfAssetInspectionBudget(int maximumWork, CancellationToken cancellationToken,
        string limitName = nameof(PdfAssetExtractionOptions.MaxInspectionWork)) {
        _maximumWork = maximumWork;
        _limitName = limitName;
        CancellationToken = cancellationToken;
    }

    internal CancellationToken CancellationToken { get; }

    internal void Consume(long units) {
        CancellationToken.ThrowIfCancellationRequested();
        _used = checked(_used + units);
        if (_used > _maximumWork) throw PdfReadLimit.Exceeded(_limitName, _maximumWork, _used);
    }
}
