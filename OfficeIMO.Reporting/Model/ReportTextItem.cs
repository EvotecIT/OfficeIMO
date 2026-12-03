namespace OfficeIMO.Reporting.Model;

internal enum ReportTextAlignment { Left, Right, NumericRight, Center }

internal sealed class ReportTextItem : ReportItem {
    private readonly IReadOnlyList<ReportExpression> _runs;
    private readonly double _fontSize;
    private readonly ReportTextAlignment _alignment;
    private readonly bool _bold;
    private readonly string? _numberFormat;
    private readonly ReportTextDecoration _decoration;
    private readonly bool _isFieldHeading;

    internal ReportTextItem(ReportRectangle rectangle, IEnumerable<ReportExpression> runs, double fontSize,
        ReportTextAlignment alignment = ReportTextAlignment.Left, bool bold = false, string? numberFormat = null,
        ReportTextDecoration decoration = default, bool isFieldHeading = false)
        : base(rectangle) {
        _runs = runs.ToArray();
        _fontSize = fontSize;
        _alignment = alignment;
        _bold = bold;
        _numberFormat = numberFormat;
        _decoration = decoration;
        _isFieldHeading = isFieldHeading;
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        if (Rectangle.Height > availableBandHeight + 0.001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Textbox", "A textbox exceeds the available band height.");
        }
        scope.SpendWork(_runs.Count);
        var pieces = new string[_runs.Count];
        var alignment = _alignment == ReportTextAlignment.NumericRight ? ReportTextAlignment.Left : _alignment;
        for (int i = 0; i < _runs.Count; i++) {
            object? item = _runs[i].Evaluate(scope, cancellationToken);
            string piece = item is IFormattable formatted && _numberFormat is not null
                ? formatted.ToString(_numberFormat, scope.Culture)
                : Convert.ToString(item, scope.Culture) ?? string.Empty;
            scope.SpendWork(piece.Length);
            pieces[i] = piece;
            if (_alignment == ReportTextAlignment.NumericRight && _runs.Count == 1) {
                if (item is decimal or double or float or byte or sbyte or short or ushort or int or uint or long or ulong) {
                    alignment = ReportTextAlignment.Right;
                }
            }
        }
        string value = string.Concat(pieces);
        if (Rectangle.Left + Rectangle.Width > availableWidth + 0.001) {
            throw new ReportException("REPORT_WIDTH_OVERFLOW", "Textbox", "A textbox exceeds the report or cell width.");
        }

        var rectangle = Rectangle with { Top = 0 };
        yield return new ReportBand(Rectangle.Height,
            new[] { new PlacedReportText(rectangle, value, _fontSize, alignment, _bold, _decoration, _isFieldHeading) });
    }
}
