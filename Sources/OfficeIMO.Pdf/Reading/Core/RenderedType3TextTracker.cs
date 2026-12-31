namespace OfficeIMO.Pdf;

internal sealed class RenderedType3TextTracker {
    private readonly HashSet<double> _paintOrders = new HashSet<double>();
    private readonly HashSet<PdfContentOrderKey> _contentOrderKeys = new HashSet<PdfContentOrderKey>();

    internal void Add(double paintOrder, PdfContentOrderKey? contentOrderKey) {
        if (contentOrderKey != null) {
            _contentOrderKeys.Add(contentOrderKey);
        } else {
            _paintOrders.Add(paintOrder);
        }
    }

    /// <summary>The position of the text that a glyph drawing belongs to, or null when it belongs to none.</summary>
    internal PdfContentOrderKey? FindText(PdfContentOrderKey? drawing) => drawing?.FindPrefix(_contentOrderKeys);

    /// <summary>Indicates whether no Type 3 text has been rendered.</summary>
    internal bool IsEmpty => _paintOrders.Count == 0 && _contentOrderKeys.Count == 0;

    internal bool Contains(double paintOrder, PdfContentOrderKey? contentOrderKey) =>
        contentOrderKey != null
            ? _contentOrderKeys.Contains(contentOrderKey)
            : _paintOrders.Contains(paintOrder);
}
