namespace OfficeIMO.Pdf;

public sealed partial class PdfPageCanvas {
    /// <summary>
    /// Groups positioned text fragments under one logical replacement string for extraction and accessibility.
    /// Child paint remains unchanged while readers that honor <c>ActualText</c> receive the supplied logical text once.
    /// </summary>
    public PdfPageCanvas ActualText(string text, Action<PdfPageCanvas> build) => ActualText(text, build, logicalOrder: null, isCallerText: true);

    internal PdfPageCanvas ActualText(string text, Action<PdfPageCanvas> build, long? logicalOrder, bool isCallerText = false) {
        return AddActualText(text, 0D, 0D, hasPosition: false, build, logicalOrder: logicalOrder, isCallerText: isCallerText);
    }

    /// <summary>
    /// Groups positioned paint under one logical replacement string and anchors the invisible
    /// extraction span at an absolute top-left page coordinate.
    /// </summary>
    public PdfPageCanvas ActualText(string text, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, Action<PdfPageCanvas> build) => ActualText(text, x.ToPoints(), y.ToPoints(), build, logicalOrder: null, isCallerText: true);

    internal PdfPageCanvas ActualText(string text, double x, double y, Action<PdfPageCanvas> build, long? logicalOrder, bool isCallerText = false) {
        ValidateCanvasCoordinate(x, nameof(x));
        ValidateCanvasCoordinate(y, nameof(y));
        return AddActualText(text, x, y, hasPosition: true, build, logicalOrder: logicalOrder, isCallerText: isCallerText);
    }

    /// <summary>
    /// Groups paint under a logical replacement with an extraction rectangle in
    /// top-left page coordinates. The rectangle preserves spacing between adjacent
    /// spans; the paint remains owned by the same replacement for extraction and editing.
    /// </summary>
    public PdfPageCanvas ActualText(string text, global::OfficeIMO.OfficeLength x, global::OfficeIMO.OfficeLength y, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height, Action<PdfPageCanvas> build) => ActualText(text, x.ToPoints(), y.ToPoints(), width.ToPoints(), height.ToPoints(), build, logicalOrder: null, isCallerText: true);

    internal PdfPageCanvas ActualText(string text, double x, double y, double width, double height, Action<PdfPageCanvas> build, long? logicalOrder, bool isCallerText = false) {
        ValidateCanvasCoordinate(x, nameof(x));
        ValidateCanvasCoordinate(y, nameof(y));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        return AddActualText(text, x, y, hasPosition: true, build, width, height, logicalOrder: logicalOrder, isCallerText: isCallerText);
    }

    /// <summary>Retains fragment paint and interactions without contributing a second logical text value.</summary>
    internal PdfPageCanvas SuppressTextExtraction(Action<PdfPageCanvas> build) =>
        AddActualText(string.Empty, 0D, 0D, hasPosition: false, build, allowEmpty: true);

    private PdfPageCanvas AddActualText(string text, double x, double y, bool hasPosition, Action<PdfPageCanvas> build,
        double width = 0D, double height = 0D, bool allowEmpty = false, long? logicalOrder = null, bool isCallerText = false) {
        Guard.NotNull(text, nameof(text));
        if (text.Length == 0 && !allowEmpty) throw new ArgumentException("Canvas actual text cannot be empty.", nameof(text));
        Guard.NotNull(build, nameof(build));
        var nestedCanvas = new PdfPageCanvas(allowOutOfPageCoordinates: true);
        build(nestedCanvas);
        if (nestedCanvas.Items.Count == 0) {
            throw new ArgumentException("Canvas actual-text groups require at least one content item.", nameof(build));
        }
        _items.Add(new PdfCanvasActualTextItem(text, x, y, hasPosition, nestedCanvas.Items, width, height, logicalOrder, isCallerText));
        return this;
    }

}

internal sealed class PdfCanvasActualTextItem : PdfCanvasItem {
    public PdfCanvasActualTextItem(string text, double x, double y, bool hasPosition, IReadOnlyList<PdfCanvasItem> items, double width = 0D, double height = 0D, long? logicalOrder = null, bool isCallerText = false)
        : base(x, y) {
        Text = text;
        HasPosition = hasPosition;
        Items = items;
        Width = width;
        Height = height;
        LogicalOrder = logicalOrder;
        IsCallerText = isCallerText;
    }

    /// <summary>Whether the text and its position come from the caller of the public API rather than from a converter that paints the same text.</summary>
    internal bool IsCallerText { get; }

    internal long? LogicalOrder { get; }
    public double Width { get; }
    public double Height { get; }
    public bool UsesBounds => Width > 0D && Height > 0D;
    public string Text { get; }
    public bool HasPosition { get; }
    public IReadOnlyList<PdfCanvasItem> Items { get; }
}
