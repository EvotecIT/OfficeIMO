namespace OfficeIMO.Reporting.Model;

internal sealed class ReportTextItem : ReportItem {
    private readonly IReadOnlyList<ReportExpression> _runs;
    private readonly double _fontSize;
    private readonly bool _alignNumbersRight;

    internal ReportTextItem(ReportRectangle rectangle, IEnumerable<ReportExpression> runs, double fontSize, bool alignNumbersRight = false)
        : base(rectangle) {
        _runs = runs.ToArray();
        _fontSize = fontSize;
        _alignNumbersRight = alignNumbersRight;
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
        bool alignRight = false;
        for (int i = 0; i < _runs.Count; i++) {
            object? item = _runs[i].Evaluate(scope, cancellationToken);
            string piece = Convert.ToString(item, scope.Culture) ?? string.Empty;
            scope.SpendWork(piece.Length);
            pieces[i] = piece;
            alignRight = _alignNumbersRight && _runs.Count == 1
                && item is decimal or double or float or byte or sbyte or short or ushort or int or uint or long or ulong;
        }
        string value = string.Concat(pieces);
        if (Rectangle.Left + Rectangle.Width > availableWidth + 0.001) {
            throw new ReportException("REPORT_WIDTH_OVERFLOW", "Textbox", "A textbox exceeds the report or cell width.");
        }

        var rectangle = Rectangle with { Top = 0 };
        yield return new ReportBand(Rectangle.Height, new[] { new PlacedReportText(rectangle, value, _fontSize, alignRight) });
    }
}
