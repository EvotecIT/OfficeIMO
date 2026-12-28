namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    // Text-object state: the tracked text and line matrices, spacing and scaling, the text-state cache, the
    // open text-show bookkeeping and synthetic weight. Most builders draw a line, a fill or a clip and never
    // write text, so this is made on first use rather than with every builder.
    private sealed class TextState {
        internal double _textA = 1, _textB, _textC, _textD = 1, _textE, _textF, _lineE, _lineF;
        internal double _textScale = 1, _textLeading, _textWordSpacing, _textCharacterSpacing;
        internal bool _syntheticOblique, _hasTextMatrix;
        // The PDF line matrix no longer equals the tracked line origin: a repositioning was
        // folded into a TJ adjustment, so later relative moves must restate the text matrix.
        internal bool _isolatedText;
        internal bool _showsRightToLeft;
        // Text-state cache, valid only inside the current text object while every byte appended
        // since the builder's last write is marked-content syntax.
        internal bool _inText, _positionKnown, _wordSpacingKnown, _characterSpacingKnown;
        internal string? _fontResource;
        internal double _fontSize;
        internal bool _fontPrecise;
        internal global::OfficeIMO.OfficeColor? _fillColor;
        internal int _ownedLength = -1;
        // The last text-show operator this builder wrote. While it is still the tail of the
        // stream, following glyphs and same-baseline moves extend its TJ array.
        internal int _showStart = -1, _showEnd = -1, _showElements, _lastNumberStart;
        internal bool _showArray, _showEndsWithNumber;
        internal double _showFontSize, _lastNumber;
        // Text painted on a placement grid (see PdfWriter.ContentStream.TextPlacement.cs): how far the pen is from
        // the tracked layout position, the next glyph's grid position, how far the glyph widths have the pen from it,
        // where the current measure starts on the grid and in the layout, and the font size in force.
        internal double _penOffset, _gridPosition, _gridDrift, _gridStart, _gridStartLayout, _gridSteps, _paintedFontSize;
        internal bool _onGrid, _gridAfterSpace, _gridRestart;
        internal int _gridBlockStart = int.MaxValue;
        internal PdfTextPlacement? _gridPlacement;
        // Where the text on the grid ended in the text object before this one.
        internal (double X, double Y)? _gridEnd;
        internal bool _lastNumberPrecise;
        // Made on first use: most builders write an operator or two and never encode glyph codes.
        internal int[] _codeBuffer = Array.Empty<int>();
        internal bool _syntheticBold, _syntheticWeightScope, _outlined;
        internal int _textObjectStart;
        internal OfficeColor _textEntryFillColor = OfficeColor.Black;
        internal int _textEntryRenderingMode;

        // Every field back to its initial value, keeping only the code buffer's storage.
        internal void Reset() {
            _textA = 1; _textB = 0; _textC = 0; _textD = 1; _textE = 0; _textF = 0; _lineE = 0; _lineF = 0;
            _textScale = 1; _textLeading = 0; _textWordSpacing = 0; _textCharacterSpacing = 0;
            _syntheticOblique = false; _hasTextMatrix = false;
            _isolatedText = false;
            _showsRightToLeft = false;
            _inText = false; _positionKnown = false; _wordSpacingKnown = false; _characterSpacingKnown = false;
            _fontResource = null;
            _fontSize = 0;
            _fontPrecise = false;
            _fillColor = null;
            _ownedLength = -1;
            _showStart = -1; _showEnd = -1; _showElements = 0; _lastNumberStart = 0;
            _showArray = false; _showEndsWithNumber = false;
            _showFontSize = 0; _lastNumber = 0;
            _penOffset = 0; _gridPosition = 0; _gridDrift = 0; _gridStart = 0; _gridStartLayout = 0; _gridSteps = 0; _paintedFontSize = 0; _onGrid = false; _gridAfterSpace = false; _gridRestart = false; _gridBlockStart = int.MaxValue; _gridPlacement = null; _gridEnd = null;
            _lastNumberPrecise = false;
            _syntheticBold = false; _syntheticWeightScope = false; _outlined = false;
            _textObjectStart = 0;
            _textEntryFillColor = OfficeColor.Black;
            _textEntryRenderingMode = 0;
        }
    }

    private TextState? _text;
    private TextState T => _text ??= new TextState();

    /// <summary>
    /// Returns the builder to the state of a new one writing to <paramref name="sb"/>, keeping its text state and
    /// code buffer so a writer that paints many small text objects can reuse one builder for all of them.
    /// </summary>
    internal ContentStreamBuilder Reset(StringBuilder sb) {
        Guard.NotNull(sb, nameof(sb));
        _sb = sb;
        _paintFillColor = OfficeColor.Black;
        _deferredGlyphArt?.Clear();
        _textRenderingMode = 0;
        _savedStates = 0;
        _outerSavedState = default;
        _textStates?.Clear();
        _text?.Reset();
        return this;
    }
}
