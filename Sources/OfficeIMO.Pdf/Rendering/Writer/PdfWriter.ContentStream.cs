using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    private StringBuilder _sb;

    public ContentStreamBuilder(StringBuilder sb) {
        Guard.NotNull(sb, nameof(sb));
        _sb = sb;
    }

    public ContentStreamBuilder SaveState() {
        TextState? text = _text;
        var state = text == null
            ? (1D, 0D, 0D, 0D, false, false, _paintFillColor)
            : (text._textScale, text._textLeading, text._textWordSpacing, text._textCharacterSpacing, text._syntheticOblique, text._syntheticBold, _paintFillColor);
        if (_savedStates++ == 0) _outerSavedState = state;
        else (_textStates ??= new(2)).Push(state);
        InvalidateTextStateCache();
        AppendGraphicsSave(_sb);
        return this;
    }

    public ContentStreamBuilder RestoreState() {
        if (_savedStates > 0) {
            var state = --_savedStates == 0 ? _outerSavedState : _textStates!.Pop();
            // A builder that has not written text keeps its default text state until something sets it.
            if (_text != null || state.Scale != 1D || state.Leading != 0D || state.WordSpacing != 0D || state.CharacterSpacing != 0D ||
                state.SyntheticOblique || state.SyntheticBold) {
                TextState text = T;
                text._textScale = state.Scale; text._textLeading = state.Leading; text._textWordSpacing = state.WordSpacing;
                text._textCharacterSpacing = state.CharacterSpacing;
                text._syntheticOblique = state.SyntheticOblique;
                text._syntheticBold = state.SyntheticBold;
            }
            _paintFillColor = state.PaintFillColor;
        }
        InvalidateTextStateCache();
        AppendGraphicsRestore(_sb);
        return this;
    }

    /// <summary>Writes a graphics-only scope without creating an independent text-state cache.</summary>
    internal static void AppendGraphicsSave(StringBuilder output) => output.Append("q\n");

    /// <summary>Closes a graphics-only scope; a retained text builder must use <see cref="RestoreState"/>.</summary>
    internal static void AppendGraphicsRestore(StringBuilder output) => output.Append("Q\n");

    public ContentStreamBuilder GraphicsState(string resourceName) {
        Guard.NotNullOrWhiteSpace(resourceName, nameof(resourceName));
        if (resourceName[0] == '/') {
            _sb.Append(resourceName);
        } else {
            _sb.Append('/').Append(resourceName);
        }

        // An ExtGState can select a font.
        InvalidateTextStateCache();
        _sb.Append(" gs\n");
        return this;
    }

    public ContentStreamBuilder FillColor(global::OfficeIMO.OfficeColor color) {
        color = PdfThemeColors.Literal(color);
        if (SyncTextState() && T._fillColor.HasValue && T._fillColor.Value.Equals(color)) return this;
        _paintFillColor = color;
        _sb.Append(F(color.ToNormalizedRgb().R)).Append(' ').Append(F(color.ToNormalizedRgb().G)).Append(' ').Append(F(color.ToNormalizedRgb().B)).Append(" rg\n");
        if (_text?._syntheticBold == true) StrokeColor(color);
        if (_text?._inText == true) {
            T._fillColor = color;
            OwnWrite();
        }
        return this;
    }

    public ContentStreamBuilder FillGray(double gray) {
        if (_text != null) _text._fillColor = null;
        _paintFillColor = OfficeColor.FromNormalizedRgb(gray, gray, gray);
        _sb.Append(F(gray)).Append(" g\n");
        if (_text?._syntheticBold == true) StrokeColor(_paintFillColor);
        return this;
    }

    public ContentStreamBuilder StrokeColor(global::OfficeIMO.OfficeColor color) {
        color = PdfThemeColors.Literal(color);
        _sb.Append(F(color.ToNormalizedRgb().R)).Append(' ').Append(F(color.ToNormalizedRgb().G)).Append(' ').Append(F(color.ToNormalizedRgb().B)).Append(" RG\n");
        return this;
    }

    public ContentStreamBuilder LineWidth(double width, bool preciseCoordinates = false) {
        if (preciseCoordinates) {
            _sb.AppendPrecise(width).Append(" w\n");
            return this;
        }
        _sb.Append(F(width)).Append(" w\n");
        return this;
    }

    public ContentStreamBuilder LineCap(int lineCap) {
        _sb.Append(lineCap.ToString(CultureInfo.InvariantCulture)).Append(" J\n");
        return this;
    }

    public ContentStreamBuilder LineJoin(int lineJoin) {
        _sb.Append(lineJoin.ToString(CultureInfo.InvariantCulture)).Append(" j\n");
        return this;
    }

    public ContentStreamBuilder MiterLimit(double miterLimit) {
        _sb.Append(F(miterLimit)).Append(" M\n");
        return this;
    }

    public ContentStreamBuilder StrokeDash(params double[] pattern) {
        return StrokeDash(pattern, 0D);
    }

    public ContentStreamBuilder StrokeDash(IReadOnlyList<double> pattern, double phase) {
        Guard.NotNull(pattern, nameof(pattern));
        _sb.Append('[');
        for (int i = 0; i < pattern.Count; i++) {
            if (i > 0) {
                _sb.Append(' ');
            }

            _sb.Append(F(pattern[i]));
        }

        _sb.Append("] ").Append(F(phase)).Append(" d\n");
        return this;
    }

    public ContentStreamBuilder Rectangle(double x, double y, double width, double height, bool preciseCoordinates = false) {
        if (preciseCoordinates) {
            _sb.AppendPrecise(x).Append(' ').AppendPrecise(y).Append(' ')
                .AppendPrecise(width).Append(' ').AppendPrecise(height).Append(" re");
            return this;
        }
        _sb.Append(F(x)).Append(' ').Append(F(y)).Append(' ').Append(F(width)).Append(' ').Append(F(height)).Append(" re");
        return this;
    }

    public ContentStreamBuilder FillPath(OfficeFillRule fillRule = OfficeFillRule.NonZero) {
        _sb.Append(fillRule == OfficeFillRule.EvenOdd ? " f*\n" : " f\n");
        return this;
    }

    public ContentStreamBuilder FillStrokePath(OfficeFillRule fillRule = OfficeFillRule.NonZero) {
        _sb.Append(fillRule == OfficeFillRule.EvenOdd ? " B*\n" : " B\n");
        return this;
    }

    public ContentStreamBuilder StrokePath() {
        _sb.Append(" S\n");
        return this;
    }

    public ContentStreamBuilder MoveTo(double x, double y, bool preciseCoordinates = false) {
        if (preciseCoordinates) {
            _sb.AppendPrecise(x).Append(' ').AppendPrecise(y).Append(" m");
            return this;
        }
        _sb.Append(F(x)).Append(' ').Append(F(y)).Append(" m");
        return this;
    }

    public ContentStreamBuilder PathSeparator() {
        _sb.Append('\n');
        return this;
    }

    public ContentStreamBuilder LineTo(double x, double y, bool preciseCoordinates = false) {
        if (preciseCoordinates) {
            _sb.Append(' ').AppendPrecise(x).Append(' ').AppendPrecise(y).Append(" l");
            return this;
        }
        _sb.Append(' ').Append(F(x)).Append(' ').Append(F(y)).Append(" l");
        return this;
    }

    public ContentStreamBuilder CubicTo(double x1, double y1, double x2, double y2, double x3, double y3) {
        _sb.Append(' ')
            .Append(F(x1)).Append(' ').Append(F(y1)).Append(' ')
            .Append(F(x2)).Append(' ').Append(F(y2)).Append(' ')
            .Append(F(x3)).Append(' ').Append(F(y3)).Append(" c");
        return this;
    }

    public ContentStreamBuilder ClosePath() {
        _sb.Append(" h");
        return this;
    }

    public ContentStreamBuilder EndPath() {
        _sb.Append(" n\n");
        return this;
    }

    public ContentStreamBuilder ClipPath() {
        _sb.Append(" W");
        return this;
    }

    public ContentStreamBuilder ClipPath(OfficeFillRule fillRule) {
        _sb.Append(fillRule == OfficeFillRule.EvenOdd ? " W*" : " W");
        return this;
    }

    public ContentStreamBuilder TransformMatrix(double a, double b, double c, double d, double e, double f, bool preciseCoordinates = false) {
        AppendTransformMatrix(_sb, a, b, c, d, e, f, preciseCoordinates);
        return this;
    }

    /// <summary>Writes the existing transform syntax for a graphics-only scope.</summary>
    internal static void AppendGraphicsTransform(StringBuilder output, OfficeTransform transform) =>
        AppendTransformMatrix(output, transform.M11, transform.M12, transform.M21, transform.M22, transform.OffsetX, transform.OffsetY, preciseCoordinates: false);

    private static void AppendTransformMatrix(StringBuilder output, double a, double b, double c, double d, double e, double f, bool preciseCoordinates) {
        if (preciseCoordinates) {
            output.AppendPrecise(a).Append(' ').AppendPrecise(b).Append(' ')
                .AppendPrecise(c).Append(' ').AppendPrecise(d).Append(' ')
                .AppendPrecise(e).Append(' ').AppendPrecise(f).Append(" cm\n");
            return;
        }
        output.Append(MatrixNumber(a)).Append(' ')
            .Append(MatrixNumber(b)).Append(' ')
            .Append(MatrixNumber(c)).Append(' ')
            .Append(MatrixNumber(d)).Append(' ')
            .Append(MatrixNumber(e)).Append(' ')
            .Append(MatrixNumber(f)).Append(" cm\n");
    }

    public ContentStreamBuilder TransformMatrix(OfficeTransform transform) =>
        TransformMatrix(transform.M11, transform.M12, transform.M21, transform.M22, transform.OffsetX, transform.OffsetY);

    public ContentStreamBuilder XObject(string resourceName) {
        Guard.NotNullOrWhiteSpace(resourceName, nameof(resourceName));
        if (resourceName[0] == '/') {
            _sb.Append(resourceName);
        } else {
            _sb.Append('/').Append(resourceName);
        }

        _sb.Append(" Do\n");
        return this;
    }

    public ContentStreamBuilder Shading(string resourceName) {
        Guard.NotNullOrWhiteSpace(resourceName, nameof(resourceName));
        if (resourceName[0] == '/') {
            _sb.Append(resourceName);
        } else {
            _sb.Append('/').Append(resourceName);
        }

        _sb.Append(" sh\n");
        return this;
    }

    public ContentStreamBuilder BeginText() {
        T._textObjectStart = _sb.Length;
        T._textEntryFillColor = _paintFillColor;
        T._textEntryRenderingMode = _textRenderingMode;
        ResetTrackedTextMatrix();
        InvalidateTextStateCache();
        T._showEnd = -1;
        _sb.Append("BT\n");
        T._inText = true;
        T._ownedLength = _sb.Length;
        return this;
    }

    public ContentStreamBuilder EndText() {
        T._inText = false;
        T._showEnd = -1;
        InvalidateTextStateCache();
        _sb.Append("ET\n");
        FlushDeferredGlyphArt();
        if (T._syntheticWeightScope) {
            _sb.Append("Q\n");
            _paintFillColor = T._textEntryFillColor;
            // Q also restores every text rendering mode set inside the scoped text object.
            _textRenderingMode = T._textEntryRenderingMode;
            T._syntheticWeightScope = false;
        }
        T._syntheticBold = false;
        T._outlined = false;
        return this;
    }

    public ContentStreamBuilder Font(string resourceName, double size, bool syntheticOblique = false, bool preserveLogicalPrecision = false, bool syntheticBold = false) {
        Guard.NotNullOrWhiteSpace(resourceName, nameof(resourceName));
        if (SyncTextState() && T._syntheticOblique == syntheticOblique && T._syntheticBold == syntheticBold && T._fontSize == size &&
            T._fontPrecise == preserveLogicalPrecision && string.Equals(T._fontResource, resourceName, StringComparison.Ordinal)) return this;
        ApplySyntheticWeight(size, syntheticBold);
        _sb.Append('/').Append(resourceName).Append(' ');
        if (preserveLogicalPrecision) _sb.AppendPrecise(size);
        else _sb.Append(F(size));
        _sb.Append(" Tf\n");
        if (T._inText) {
            T._fontResource = resourceName;
            T._fontSize = T._paintedFontSize = size;
            T._fontPrecise = preserveLogicalPrecision;
            OwnWrite();
        }
        if (T._syntheticOblique != syntheticOblique) {
            double previousShear = T._syntheticOblique ? SyntheticObliqueShear : 0D;
            T._syntheticOblique = syntheticOblique;
            if (T._hasTextMatrix) {
                double nextShear = syntheticOblique ? SyntheticObliqueShear : 0D;
                TextMatrixApplied(T._textA, T._textB,
                    T._textC + (nextShear - previousShear) * T._textA,
                    T._textD + (nextShear - previousShear) * T._textB,
                    T._textE, T._textF);
            }
        }
        return this;
    }

    public ContentStreamBuilder TextLeading(double leading) {
        T._textLeading = leading;
        SyncTextState();
        _sb.Append(F(leading)).Append(" TL\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder TextMatrix(double x, double y) {
        return TextMatrix(1, 0, 0, 1, x, y);
    }

    public ContentStreamBuilder TextMatrix(double a, double b, double c, double d, double e, double f, bool precisePosition = false) {
        double shear = T._syntheticOblique ? SyntheticObliqueShear : 0D;
        return TextMatrixApplied(a, b, c + shear * a, d + shear * b, e, f, precisePosition);
    }

    private ContentStreamBuilder TextMatrixApplied(double a, double b, double c, double d, double e, double f, bool precisePosition = false) {
        if (!precisePosition && SyncTextState() && TryFoldTextMatrix(a, b, c, d, e, f)) return this;
        // Track the serialized matrix: later TJ moves are relative to what viewers read.
        TrackTextMatrix(Serialized(a), Serialized(b), Serialized(c), Serialized(d), precisePosition ? e : Serialized(e), precisePosition ? f : Serialized(f));
        _sb.Append(F(a)).Append(' ')
            .Append(F(b)).Append(' ')
            .Append(F(c)).Append(' ')
            .Append(F(d)).Append(' ');
        if (precisePosition) {
            _sb.AppendPrecise(e).Append(' ').AppendPrecise(f);
        } else {
            _sb.Append(F(e)).Append(' ').Append(F(f));
        }
        _sb.Append(" Tm\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder MoveText(double x, double y) {
        double shear = T._syntheticOblique ? SyntheticObliqueShear : 0D;
        double xAdvance = T._textA * x + (T._textC - shear * T._textA) * y;
        double yAdvance = T._textB * x + (T._textD - shear * T._textB) * y;
        if (T._isolatedText || T._syntheticOblique) return TextMatrixApplied(T._textA, T._textB, T._textC, T._textD, T._lineE + xAdvance, T._lineF + yAdvance);
        T._lineE += xAdvance; T._lineF += yAdvance;
        T._textE = T._lineE; T._textF = T._lineF;
        SyncTextState();
        _sb.Append(F(x)).Append(' ').Append(F(y)).Append(" Td\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder NextTextLine() {
        if (T._isolatedText || T._syntheticOblique) return MoveText(0, -T._textLeading);
        T._lineE -= T._textC * T._textLeading; T._lineF -= T._textD * T._textLeading;
        T._textE = T._lineE; T._textF = T._lineF;
        SyncTextState();
        _sb.Append("T*\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder WordSpacing(double spacing) {
        if (SyncTextState() && T._wordSpacingKnown && T._textWordSpacing == spacing) return this;
        T._textWordSpacing = spacing;
        _sb.Append(F(spacing)).Append(" Tw\n");
        if (T._inText) {
            T._wordSpacingKnown = true;
            OwnWrite();
        }
        return this;
    }

    public ContentStreamBuilder CharacterSpacing(double spacing) {
        if (double.IsNaN(spacing) || double.IsInfinity(spacing)) {
            throw new ArgumentOutOfRangeException(nameof(spacing), "PDF character spacing must be finite.");
        }
        if (SyncTextState() && T._characterSpacingKnown && T._textCharacterSpacing == spacing) return this;
        T._textCharacterSpacing = spacing;
        _sb.Append(F(spacing)).Append(" Tc\n");
        if (T._inText) {
            T._characterSpacingKnown = true;
            OwnWrite();
        }
        return this;
    }

    public ContentStreamBuilder HorizontalTextScaling(double percentage) {
        if (percentage <= 0D || double.IsNaN(percentage) || double.IsInfinity(percentage)) {
            throw new ArgumentOutOfRangeException(nameof(percentage), "PDF horizontal text scaling must be positive and finite.");
        }

        T._textScale = percentage / 100D;
        SyncTextState();
        _sb.Append(F(percentage)).Append(" Tz\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder TextRise(double rise) {
        SyncTextState();
        _sb.Append(F(rise)).Append(" Ts\n");
        OwnWrite();
        return this;
    }

    public ContentStreamBuilder TextRenderingMode(int mode) {
        if (mode < 0 || mode > 7) {
            throw new ArgumentOutOfRangeException(nameof(mode), "PDF text rendering mode must be between 0 and 7.");
        }

        SyncTextState();
        _textRenderingMode = mode;
        _sb.Append(mode.ToString(CultureInfo.InvariantCulture)).Append(" Tr\n");
        OwnWrite();
        return this;
    }

    /// <summary>Ends text-show coalescing so the next text matrix is written explicitly (tab stops, leaders).</summary>
    public ContentStreamBuilder BreakTextRun() {
        if (_text != null) _text._showEnd = -1;
        return this;
    }

    public ContentStreamBuilder ShowHexText(string hexText) {
        Guard.NotNull(hexText, nameof(hexText));
        // The caller owns positioning for raw show strings.
        T._showEnd = -1;
        T._positionKnown = false;
        _sb.Append('<').Append(hexText).Append("> Tj\n");
        return this;
    }

    public ContentStreamBuilder ShowText(PdfTextShowCommand command, double fontSize, double currentTextRise = 0D, bool suppressActualText = false) {
        Guard.NotNull(command, nameof(command));
        if (fontSize <= 0 || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) {
            throw new ArgumentOutOfRangeException(nameof(fontSize), "PDF text font size must be positive and finite.");
        }

        if (command.SourceText is { } sourceText && !suppressActualText) {
            _sb.Append("/Span << /ActualText ").Append(PdfSyntaxEscaper.TextString(sourceText)).Append(" >> BDC\n");
            ShowText(command, fontSize, currentTextRise, suppressActualText: true);
            _sb.Append("EMC\n");
            return this;
        }

        SyncTextState();
        int renderingMode = _textRenderingMode;
        bool paintArt = TryQueueColorGlyphArt(command, fontSize, currentTextRise);
        if (paintArt) TextRenderingMode(3);
        if (!suppressActualText && command.ActualText != null && command.VisualGlyphs is { } visualGlyphs && command.Pinner != null &&
            PdfGlyphClusters.ShowsRightToLeftText(visualGlyphs, HasRightToLeftLetters)) {
            WriteDirectionalGlyphs(visualGlyphs, command.Pinner is PdfGlyphTextPins pins ? command.ForDirectionalLetters(pins) : command, fontSize, currentTextRise);
            if (paintArt) TextRenderingMode(renderingMode);
            return this;
        }
        if (!suppressActualText && !command.IsScalarBidi && command.LogicalGlyphs is { } logicalGlyphs) {
            if (command.IsolatedRightToLeft) {
                T._showEnd = -1;
                T._showsRightToLeft = true;
                if (command.Pinner is PdfGlyphTextPins letterPins) command = command.ForDirectionalLetters(letterPins);
            }
            WriteLogicalGlyphs(logicalGlyphs, command, fontSize, currentTextRise, directional: HasRightToLeftLetters);
            if (command.IsolatedRightToLeft) T._showEnd = -1;
            if (paintArt) TextRenderingMode(renderingMode);
            return this;
        }

        UseSelectedFontSize();
        bool marked = !suppressActualText && command.ActualText != null;
        if (marked) {
            _sb.Append("/Span << /ActualText ")
                .Append(PdfSyntaxEscaper.TextString(command.ActualText!))
                .Append(" >> BDC\n");
        }

        if (!command.HasPositioning) {
            OpenShow(fontSize);
            if (command.HasJustificationAdvances && command.GlyphCount > 0) {
                string hex = command.GlyphHex;
                int codeLength = hex.Length / command.GlyphCount;
                for (int index = 0; index < command.GlyphCount; index++) {
                    ShowHexElement(hex.Substring(index * codeLength, codeLength));
                    double adjustment = command.SimpleFontKerning?[index] ?? 0D;
                    adjustment += command.GetJustificationAdvance(index) * 1000D / fontSize / T._textScale;
                    if (adjustment != 0D) ShowNumberElement(-adjustment);
                }
            } else if (command.SimpleFontKerning is { } kerning) {
                string hex = command.GlyphHex;
                for (int index = 0; index < kerning.Length && index * 2 + 1 < hex.Length; index++) {
                    ShowHexElement(hex.Substring(index * 2, 2));
                    if (kerning[index] != 0) ShowNumberElement(-kerning[index]);
                }
            } else {
                ShowHexElement(command.GlyphHex);
            }
            CloseShow();
        } else {
            double tracking1000 = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D) * 1000D / command.UnitsPerEm;
            AppendPositionedGlyphs(command.PositionedGlyphs!, fontSize, currentTextRise,
                command.NegativeTracking ? -tracking1000 : tracking1000, command.TrackingBoundaries, command);
        }

        if (marked) {
            _sb.Append("EMC\n");
            OwnWrite();
        }
        if (paintArt) TextRenderingMode(renderingMode);

        if (command.AdvanceWidth1000.HasValue) {
            double trackingAdvance = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D)
                * fontSize / command.UnitsPerEm * (command.TrackingBoundaries?.Count(boundary => boundary) ?? 0);
            AdvanceTrackedText(command.AdvanceWidth1000.Value * fontSize / 1000D
                + (command.NegativeTracking ? -trackingAdvance : trackingAdvance) + command.WordSpaceCount * T._textWordSpacing + command.GlyphCount * T._textCharacterSpacing
                + command.TotalJustificationAdvance / T._textScale);
        } else {
            T._positionKnown = false;
        }
        return this;
    }

    private void AppendPositionedGlyphs(IReadOnlyList<PdfGlyphInfo> glyphs, double fontSize, double baseTextRise,
        double tracking1000 = 0D, bool[]? trackingBoundaries = null, PdfTextShowCommand? command = null) {
        int currentOffsetY1000 = 0;
        bool open = false;
        for (int index = 0; index < glyphs.Count; index++) {
            PdfGlyphInfo glyph = glyphs[index];
            if (glyph.OffsetY1000 != currentOffsetY1000) {
                if (open) {
                    CloseShow();
                    open = false;
                }
                _sb.Append(F(baseTextRise + glyph.OffsetY1000 * fontSize / 1000D)).Append(" Ts\n");
                currentOffsetY1000 = glyph.OffsetY1000;
            }
            if (!open) {
                OpenShow(fontSize);
                open = true;
            }

            if (glyph.OffsetX1000 != 0) ShowNumberElement(-glyph.OffsetX1000);
            ShowGlyphElement(glyph.GlyphId);
            ShowNumberElement(glyph.OffsetX1000 + glyph.NominalWidth1000 - glyph.AdvanceWidth1000
                - (trackingBoundaries?[index] == true ? tracking1000 : 0D)
                - (command?.GetJustificationAdvance(index) ?? 0D) * 1000D / fontSize / T._textScale);
        }

        if (open) CloseShow();
        if (currentOffsetY1000 != 0) {
            _sb.Append(F(baseTextRise)).Append(" Ts\n");
            OwnWrite();
        }
    }

    private static double Serialized(double value) {
        if (Math.Abs(value) < 0.0005D) return 0D;
        double rounded = OfficeRounding.Round(value, 3, MidpointRounding.AwayFromZero);
        return double.IsNaN(rounded) || double.IsInfinity(rounded) ? value : rounded;
    }

#if NET6_0_OR_GREATER
    [ThreadStatic] private static char[]? _numberBuffer;

    // Matrix coefficients multiply page coordinates; three decimals can move glyphs by tenths of a point.
    private static ReadOnlySpan<char> MatrixNumber(double value) {
        value = Math.Abs(value) < 0.0000005D ? 0D : value;
        // Most placement matrices are translations; their unit and zero coefficients skip the custom format.
        if (value == 0D) return "0".AsSpan();
        if (value == 1D) return "1".AsSpan();
        return FormatNumber(value, 6);
    }

    private static ReadOnlySpan<char> F(double value) {
        if (Math.Abs(value) < 0.0005D) {
            value = 0D;
        }

        // Content streams repeat the same few numbers (colour components, font sizes, line widths, column
        // edges), and the custom "0.###" format is slow, so each thread memoises recent results in a small
        // direct-mapped table. A hit returns the exact characters the format produced for that value. The
        // clamp above is what keeps -0 (which == 0 but formats as "-0") out of the table; NaN never matches.
        double[] keys = _fKeys ??= new double[FCacheSlots];
        byte[] lengths = _fLengths ??= new byte[FCacheSlots];
        char[] chars = _fChars ??= new char[FCacheSlots * FSlotChars];
        long bits = BitConverter.DoubleToInt64Bits(value);
        int slot = (int)((ulong)(bits * unchecked((long)0x9E3779B97F4A7C15UL)) >> (64 - FCacheBits));
        int at = slot * FSlotChars;
        if (lengths[slot] != 0 && keys[slot] == value) {
            return chars.AsSpan(at, lengths[slot]);
        }

        if (!PdfNumberFormatter.TryFixedDecimals(value, 3, chars.AsSpan(at, FSlotChars), out int written)) {
            lengths[slot] = 0;
            return value.ToString("0.###", CultureInfo.InvariantCulture).AsSpan();
        }

        keys[slot] = value;
        lengths[slot] = (byte)written;
        return chars.AsSpan(at, written);
    }

    private const int FCacheBits = 10, FCacheSlots = 1 << FCacheBits, FSlotChars = 24;
    [ThreadStatic] private static double[]? _fKeys;
    [ThreadStatic] private static byte[]? _fLengths;
    [ThreadStatic] private static char[]? _fChars;

    // Formats into a reused per-thread buffer and returns a span. Every call site is _sb.Append(F(x)),
    // which copies the span immediately, so the buffer can be overwritten by the next call; this avoids
    // a throwaway string per formatted number. Span formatting / StringBuilder.Append(ReadOnlySpan)
    // are not available on netstandard2.0/net472, which fall back to ToString below.
    private static ReadOnlySpan<char> FormatNumber(double value, int decimals) {
        char[] buffer = _numberBuffer ??= new char[32];
        return PdfNumberFormatter.TryFixedDecimals(value, decimals, buffer, out int written)
            ? buffer.AsSpan(0, written)
            : PdfNumberFormatter.FixedDecimals(value, decimals).AsSpan();
    }
#else
    // Matrix coefficients multiply page coordinates; three decimals can move glyphs by tenths of a point.
    private static string MatrixNumber(double value) =>
        PdfNumberFormatter.FixedDecimals(Math.Abs(value) < 0.0000005D ? 0D : value, 6);

    private static string F(double value) {
        if (Math.Abs(value) < 0.0005D) {
            value = 0D;
        }

        // Content streams repeat the same few numbers, so each thread keeps the last string written for each
        // slot of a small direct-mapped table. The clamp above keeps -0 out of the table; NaN never matches.
        double[] keys = _fKeys ??= new double[FCacheSlots];
        string?[] texts = _fTexts ??= new string?[FCacheSlots];
        long bits = BitConverter.DoubleToInt64Bits(value);
        int slot = (int)((ulong)(bits * unchecked((long)0x9E3779B97F4A7C15UL)) >> (64 - FCacheBits));
        string? text = texts[slot];
        if (text != null && keys[slot] == value) {
            return text;
        }

        text = PdfNumberFormatter.FixedDecimals(value, 3);
        keys[slot] = value;
        texts[slot] = text;
        return text;
    }

    private const int FCacheBits = 10, FCacheSlots = 1 << FCacheBits;
    [ThreadStatic] private static double[]? _fKeys;
    [ThreadStatic] private static string?[]? _fTexts;
#endif
}
