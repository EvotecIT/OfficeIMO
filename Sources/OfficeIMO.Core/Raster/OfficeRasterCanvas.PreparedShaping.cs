namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private OfficePreparedTextShaping? _preparedShaping;
    private OfficeFontStyle _unsynthesizedStyles;
    private IOfficeFontProgram? _preparedMetricFont;
    private OfficeTrueTypeFont.ShapedTextRun? _preparedMetricRun;
    private double _preparedMetricScale;

    // State belongs to this canvas and one text element; there is no static/thread ambient state.
    // Without unsynthesizedStyles those of the enclosing text stay in force.
    internal PreparedShapingScope PushPreparedShaping(OfficePreparedTextShaping? prepared, OfficeFontStyle? unsynthesizedStyles = null) {
        OfficeFontStyle unsynthesized = unsynthesizedStyles ?? _unsynthesizedStyles;
        if (ReferenceEquals(_preparedShaping, prepared) && unsynthesized == _unsynthesizedStyles) return default;
        var scope = new PreparedShapingScope(this, _preparedShaping, _unsynthesizedStyles);
        SetPreparedShaping(prepared, unsynthesized);
        return scope;
    }

    private void SetPreparedShaping(OfficePreparedTextShaping? prepared, OfficeFontStyle unsynthesizedStyles) {
        if (ReferenceEquals(_preparedShaping, prepared) && unsynthesizedStyles == _unsynthesizedStyles) return;
        _preparedShaping = prepared;
        _unsynthesizedStyles = unsynthesizedStyles;
        _preparedMetricFont = null;
        _preparedMetricRun = null;
        _textMeasurementCache?.Clear();
        _textLineInkBoundsCache?.Clear();
        _textPaintBoundsCache?.Clear();
    }

    private IOfficeFontProgram ResolvePreparedFont() {
        if (_preparedMetricFont == null || _preparedMetricScale != FontMetricScale) {
            _preparedMetricFont = ResolveMetricScale(_preparedShaping!.Program)!;
            _preparedMetricRun = _preparedMetricFont is OfficeTrueTypeFont trueType
                ? _preparedShaping.WithMetricFont(trueType) : null;
            _preparedMetricScale = FontMetricScale;
        }
        return _preparedMetricFont;
    }

    private bool IsPreparedText(string text, IOfficeFontProgram font) =>
        _preparedShaping != null && string.Equals(text, _preparedShaping.Text, StringComparison.Ordinal) &&
        ReferenceEquals(font, ResolvePreparedFont());

    internal struct PreparedShapingScope : IDisposable {
        private OfficeRasterCanvas? _canvas;
        private readonly OfficePreparedTextShaping? _previous;
        private readonly OfficeFontStyle _previousUnsynthesizedStyles;
        internal PreparedShapingScope(OfficeRasterCanvas canvas, OfficePreparedTextShaping? previous, OfficeFontStyle previousUnsynthesizedStyles) {
            _canvas = canvas; _previous = previous; _previousUnsynthesizedStyles = previousUnsynthesizedStyles;
        }
        public void Dispose() {
            if (_canvas == null) return;
            _canvas.SetPreparedShaping(_previous, _previousUnsynthesizedStyles);
            _canvas = null;
        }
    }
}
