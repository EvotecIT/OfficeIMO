using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    internal bool HasTracking => _tracking != null;

    internal PdfTextShowCommand EncodeTextShowCommand(string text) =>
        ToTextShowCommand(text, ShapeText(text));

    internal double MeasureFontUnitAdvanceWidth1000(PdfGlyphRun run, double horizontalScaling = 100D) =>
        _fontUnitLayoutMetrics.MeasureAdvanceWidth1000(run, horizontalScaling);

    internal double MeasureShapedTextWidth(string text, PdfGlyphRun run, double fontSize, double fontMetricScale = 1D, bool useFontUnitAdvances = false) {
        double nominal = (useFontUnitAdvances ? MeasureFontUnitAdvanceWidth1000(run) : run.TotalAdvanceWidth1000) * fontSize / 1000D;
        if (_tracking == null || run.Direction == OfficeTextDirection.TopToBottom) return nominal;
        int count = 0;
        foreach (bool boundary in GetTrackingBoundaries(text, run)) if (boundary) count++;
        double adjustment = _tracking.GetAdjustment(fontSize / fontMetricScale) * fontSize / UnitsPerEm;
        return Math.Abs(nominal + (run.TotalAdvanceWidth1000 < 0 ? -adjustment : adjustment) * count);
    }

    // A caller passing shared treats the command as read-only, so a run painted again can return the command built
    // the first time. Callers that set a layout advance on the command pass false.
    private readonly PdfTextShowCommandMemo _sharedTextShowCommands = new();

    internal PdfTextShowCommand ToTextShowCommand(string text, PdfGlyphRun run, double fontMetricScale = 1D, bool shared = false) {
        // Without tracking the command depends only on the run and this program.
        if (shared && _tracking == null)
            return _sharedTextShowCommands.TryGet(run, out PdfTextShowCommand sharedCommand)
                ? sharedCommand
                : _sharedTextShowCommands.Remember(run, WithColorGlyphArt(run.ToTextShowCommand().WithPinner(_textPins), run));
        PdfTextShowCommand command = run.ToTextShowCommand().WithPinner(_textPins);
        if (_tracking == null) return WithColorGlyphArt(command, run);
        return WithColorGlyphArt(new PdfTextShowCommand(command.GlyphHex, run.Glyphs, command.ActualText,
            logicalGlyphs: command.LogicalGlyphs, advanceWidth1000: command.AdvanceWidth1000, wordSpaceCount: command.WordSpaceCount, visualGlyphs: command.VisualGlyphs,
            tracking: _tracking, unitsPerEm: UnitsPerEm, trackingBoundaries: GetTrackingBoundaries(text, run), negativeTracking: run.TotalAdvanceWidth1000 < 0, fontMetricScale: fontMetricScale, isScalarBidi: command.IsScalarBidi, isolatedRightToLeft: command.IsolatedRightToLeft)
            .WithPinner(_textPins), run);
    }

    private static bool[] GetTrackingBoundaries(string text, PdfGlyphRun run) {
        var indexes = new int[run.Glyphs.Count];
        for (int index = 0; index < indexes.Length; index++) indexes[index] = run.Glyphs[index].TextIndex;
        // PDF TJ advances happen after painting, for either sign. Core's negative contour
        // cursor advances before painting, so its first-glyph convention does not apply here.
        return OfficeOpenTypeTracking.GetBoundaries(text, indexes);
    }
}
