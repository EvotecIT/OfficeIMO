using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private const int MaxShapedTextCacheEntries = 4096;
    private const int MaximumTextOutlinePointsPerRun = 1_000_000;

    /// <summary>
    /// Draws text characters as already-shaped glyphs in painted left-to-right order. Contextual
    /// shaping and bidirectional reordering are skipped; see <see cref="OfficeDrawingText.PreservesPaintedGlyphs"/>.
    /// </summary>
    internal bool PreservePaintedGlyphOrder { get; set; }
    private Dictionary<ShapedTextKey, OfficeTextShapingResult?>? _shapedTextCache;
    private Dictionary<ShapedTextKey, OfficeManagedTextFallback>? _managedTextCache;
    private OfficeCffOperationBudget _cffOperationBudget = new OfficeCffOperationBudget();

    private bool TryGetShapedTextRun(
        string text,
        IOfficeFontProgram font,
        OfficeTextFeatureSettings? featureSettings,
        out OfficeTextShapingResult shapedRun) => TryGetShapedTextRun(
            text,
            font,
            featureSettings,
            OfficeTextElements.ResolveBaseDirection(OfficeArabicTextShaper.ToLogicalText(text)),
            out shapedRun);

    private bool TryGetShapedTextRun(
        string text,
        IOfficeFontProgram font,
        OfficeTextFeatureSettings? featureSettings,
        OfficeTextDirection direction,
        out OfficeTextShapingResult shapedRun) {
        if (IsPreparedText(text, font)) {
            shapedRun = _preparedShaping!.Result;
            return true;
        }
        if (PreservePaintedGlyphOrder) {
            shapedRun = null!;
            return false;
        }
        OfficeTextFeatureSettings resolvedFeatures = featureSettings ?? OfficeTextFeatureSettings.Default;
        IOfficeTextShapingProvider? provider = _textShapingProvider;
        if (provider == null && (!resolvedFeatures.IsDefault || OfficeManagedTextShaper.RequiresComplexLayout(text))) provider = OfficeManagedTextShapingProvider.Instance;
        if (provider == null) {
            shapedRun = null!;
            return false;
        }

        _cancellationToken.ThrowIfCancellationRequested();
        var key = new ShapedTextKey(text, font, resolvedFeatures, direction);
        Dictionary<ShapedTextKey, OfficeTextShapingResult?> cache =
            _shapedTextCache ??= new Dictionary<ShapedTextKey, OfficeTextShapingResult?>();
        if (cache.TryGetValue(key, out OfficeTextShapingResult? cached)) {
            shapedRun = cached!;
            return cached != null;
        }

        string logicalText = OfficeArabicTextShaper.ToLogicalText(text);
        OfficeTextShapingResult? result = provider.ShapeText(new OfficeTextShapingRequest(
            logicalText,
            font.DisplayName ?? string.Empty,
            // Public request access returns a copy; only the owned TrueType snapshot is reused.
            font is OfficeTrueTypeFont trueType ? trueType.FontDataForShaping : font.GetFontDataForShaping(),
            font.IsOpenTypeCff,
            font.UnitsPerEm,
            direction,
            _textShapingLanguage,
            _cancellationToken,
            font.CollectionIndex,
            (font as IOfficeVariableFontProgram)?.VariationCoordinatesForShaping,
            cloneFontData: false,
            fontProgramCacheKey: font,
            featureSettings: resolvedFeatures));
        _cancellationToken.ThrowIfCancellationRequested();
        OfficeTextShapingResult? resolved = result;
        if (cache.Count >= MaxShapedTextCacheEntries) cache.Clear();
        cache[key] = resolved;
        shapedRun = resolved!;
        return resolved != null;
    }

    internal bool TryDrawVerticalText(
        string text,
        double x,
        double y,
        double width,
        double height,
        OfficeColor color,
        double fontSize,
        OfficeFontStyle style,
        string? fontFamily,
        OfficeTextFeatureSettings? featureSettings,
        string? fontPalette,
        OfficeTextDecorationStyle underlineStyle = OfficeTextDecorationStyle.None,
        OfficeTextDecorationStyle strikethroughStyle = OfficeTextDecorationStyle.None,
        OfficeColor? decorationColor = null) {
        if (string.IsNullOrEmpty(text) || color.A == 0 || width <= 0D || height <= 0D) return true;
        if (!TryResolveVerticalTextRun(text, fontSize, style, fontFamily, featureSettings,
            out IOfficeFontProgram font, out OfficeFontStyle resolvedStyle, out OfficeTextShapingResult run)) return false;

        double size = Math.Max(1D, fontSize);
        double originX = x + width / 2D;
        double originY = y;
        OfficeFontStyle simulatedStyle = style & ~resolvedStyle;
        if (font is OfficeTrueTypeFont trueType && trueType.TryGetShapedColorTextContours(
            text, run, originX, originY, size, fontPalette, color, MaximumTextOutlinePointsPerRun,
            _cancellationToken, out List<OfficeColorGlyphContours> colorLayers)) {
            AlignVerticalColorContoursToTop(colorLayers, y);
            double inkBottom = double.NegativeInfinity;
            foreach (OfficeColorGlyphContours layer in colorLayers) {
                inkBottom = Math.Max(inkBottom, FindMaximumContourY(layer.Contours));
                if ((simulatedStyle & OfficeFontStyle.Italic) == OfficeFontStyle.Italic) SlantContours(layer.Contours, originY + size);
                PaintColorGlyphLayer(layer, (simulatedStyle & OfficeFontStyle.Bold) != 0 ? OfficeSyntheticTextStyle.BoldOffset(size) : 0D);
            }
            DrawVerticalTextDecorations(originX, y, height, inkBottom, size, style,
                underlineStyle, strikethroughStyle, decorationColor ?? color);
            return true;
        }

        List<List<OfficePoint>> contours;
        if (font is IOfficeCffBoundedFontProgram cff) {
            contours = OfficeFontContours.Mutable(cff.GetShapedTextContoursBounded(text, run, originX, originY, size, MaximumTextOutlinePointsPerRun, _cancellationToken, _cffOperationBudget));
        } else if (font is IOfficeBoundedFontProgram bounded) {
            contours = OfficeFontContours.Mutable(bounded.GetShapedTextContoursBounded(text, run, originX, originY, size, MaximumTextOutlinePointsPerRun, _cancellationToken));
        } else {
            contours = OfficeFontContours.Mutable(font.GetShapedTextContours(text, run, originX, originY, size));
            EnsureBoundedContourPoints(contours, MaximumTextOutlinePointsPerRun);
        }
        AlignVerticalContoursToTop(contours, y);
        double contourBottom = FindMaximumContourY(contours);
        if ((simulatedStyle & OfficeFontStyle.Italic) == OfficeFontStyle.Italic) SlantContours(contours, originY + size);
        PaintTextContours(contours, color, (simulatedStyle & OfficeFontStyle.Bold) != 0 ? OfficeSyntheticTextStyle.BoldOffset(size) : 0D);
        DrawVerticalTextDecorations(originX, y, height, contourBottom, size, style,
            underlineStyle, strikethroughStyle, decorationColor ?? color);
        return true;
    }

    internal bool CanDrawVerticalText(string text, double fontSize, OfficeFontStyle style,
        string? fontFamily, OfficeTextFeatureSettings? featureSettings) =>
        string.IsNullOrEmpty(text) || TryResolveVerticalTextRun(text, fontSize, style, fontFamily, featureSettings,
            out _, out _, out _);

    private bool TryResolveVerticalTextRun(string text, double fontSize, OfficeFontStyle style,
        string? fontFamily, OfficeTextFeatureSettings? featureSettings, out IOfficeFontProgram font,
        out OfficeFontStyle resolvedStyle, out OfficeTextShapingResult run) {
        font = ResolveTextFont(text, fontFamily, style, fontSize, out resolvedStyle)!;
        run = null!;
        if (font != null && TryGetShapedTextRun(text, font, featureSettings, OfficeTextDirection.TopToBottom, out run) &&
            HasUsableVerticalPositioning(run)) return true;
        if (_capturesTextPaint) {
            // The letters are stacked upright instead, which is a layout and not a wrong glyph choice.
            CapturedVerticalFallback = true;
            return false;
        }
        ReportTextShapingFallback(incomplete: true);
        return false;
    }

    private void DrawVerticalTextDecorations(
        double originX, double top, double height, double inkBottom, double size, OfficeFontStyle fontStyle,
        OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeColor color) {
        if (color.A == 0 || double.IsNegativeInfinity(inkBottom)) return;
        double length = Math.Min(height, Math.Max(0D, inkBottom - top));
        if (length <= 0D) return;
        OfficeTextDecorationStyle underline = underlineStyle != OfficeTextDecorationStyle.None ? underlineStyle :
            (fontStyle & OfficeFontStyle.Underline) != 0 ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        OfficeTextDecorationStyle strike = strikethroughStyle != OfficeTextDecorationStyle.None ? strikethroughStyle :
            (fontStyle & OfficeFontStyle.Strikethrough) != 0 ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        if (underline != OfficeTextDecorationStyle.None) {
            double x = originX + size * .45D;
            DrawTransformedTextDecoration(x, length, top, color, size, Math.PI / 2D, x, top, underline, false, false);
        }
        if (strike != OfficeTextDecorationStyle.None) {
            DrawTransformedTextDecoration(originX, length, top, color, size, Math.PI / 2D,
                originX, top, strike, false, false);
        }
    }

    private static void AlignVerticalColorContoursToTop(List<OfficeColorGlyphContours> layers, double top) {
        double minimumY = double.PositiveInfinity;
        foreach (OfficeColorGlyphContours layer in layers) {
            minimumY = Math.Min(minimumY, FindMinimumContourY(layer.Contours));
        }
        if (double.IsPositiveInfinity(minimumY)) return;
        double offsetY = top - minimumY;
        foreach (OfficeColorGlyphContours layer in layers) OffsetContours(layer.Contours, 0D, offsetY);
    }

    private static void AlignVerticalContoursToTop(List<List<OfficePoint>> contours, double top) {
        // HarfBuzz vertical origins and synthetic providers use different baseline conventions.
        // Normalize actual ink before the caller clips the run to its declared text box.
        double minimumY = FindMinimumContourY(contours);
        if (!double.IsPositiveInfinity(minimumY)) OffsetContours(contours, 0D, top - minimumY);
    }

    private static double FindMinimumContourY(List<List<OfficePoint>> contours) {
        double minimumY = double.PositiveInfinity;
        foreach (List<OfficePoint> contour in contours) {
            foreach (OfficePoint point in contour) {
                if (!double.IsNaN(point.Y) && !double.IsInfinity(point.Y)) minimumY = Math.Min(minimumY, point.Y);
            }
        }
        return minimumY;
    }

    private static double FindMaximumContourY(List<List<OfficePoint>> contours) {
        double maximumY = double.NegativeInfinity;
        foreach (List<OfficePoint> contour in contours) {
            foreach (OfficePoint point in contour) {
                if (!double.IsNaN(point.Y) && !double.IsInfinity(point.Y)) maximumY = Math.Max(maximumY, point.Y);
            }
        }
        return maximumY;
    }

    private static bool HasUsableVerticalPositioning(OfficeTextShapingResult run) {
        if (run.Direction != OfficeTextDirection.TopToBottom || run.Glyphs.Count == 0) return false;
        bool hasPenMovement = false;
        foreach (OfficeShapedGlyph glyph in run.Glyphs) {
            if (!glyph.AdvanceHeight.HasValue) return false;
            if (glyph.AdvanceHeight.Value != 0) hasPenMovement = true;
        }
        return hasPenMovement;
    }

    private double MeasureResolvedText(string text, IOfficeFontProgram font, double fontSize,
        OfficeTextFeatureSettings? featureSettings = null,
        OfficeTextDirection direction = OfficeTextDirection.Auto) {
        if (IsPreparedText(text, font))
            return _preparedMetricRun?.Measure(fontSize) ?? _preparedShaping!.Measure(fontSize);
        if (font.ProvidesComplexTextLayout) return font.Measure(text, fontSize);
        OfficeTextDirection resolvedDirection = ResolveTextDirection(text, direction);
        if (TryGetShapedTextRun(text, font, featureSettings, resolvedDirection, out OfficeTextShapingResult run)) {
            return font.MeasureShapedText(OfficeArabicTextShaper.ToLogicalText(text), run, fontSize);
        }
        OfficeManagedTextFallback fallback = GetManagedTextFallback(text, font, resolvedDirection);
        return font.Measure(fallback.Text, fontSize);
    }

    private List<List<OfficePoint>> GetResolvedTextContours(
        string text,
        IOfficeFontProgram font,
        double x,
        double y,
        double fontSize,
        OfficeTextFeatureSettings? featureSettings = null,
        OfficeTextDirection direction = OfficeTextDirection.Auto) {
        if (IsPreparedText(text, font))
            return _preparedMetricRun?.GetContours(x, y, fontSize, MaximumTextOutlinePointsPerRun, _cancellationToken)
                ?? _preparedShaping!.GetContours(x, y, fontSize, MaximumTextOutlinePointsPerRun, _cancellationToken,
                    _cffOperationBudget);
        if (font.ProvidesComplexTextLayout) {
            return GetBoundedTextContours(font, text, x, y, fontSize);
        }
        OfficeTextDirection resolvedDirection = ResolveTextDirection(text, direction);
        if (TryGetShapedTextRun(text, font, featureSettings, resolvedDirection, out OfficeTextShapingResult run)) {
            string logicalText = OfficeArabicTextShaper.ToLogicalText(text);
            if (font is IOfficeCffBoundedFontProgram cff) {
                return OfficeFontContours.Mutable(cff.GetShapedTextContoursBounded(
                    logicalText,
                    run,
                    x,
                    y,
                    fontSize,
                    MaximumTextOutlinePointsPerRun,
                    _cancellationToken,
                    _cffOperationBudget));
            }
            if (font is IOfficeBoundedFontProgram bounded) {
                return OfficeFontContours.Mutable(bounded.GetShapedTextContoursBounded(
                    logicalText,
                    run,
                    x,
                    y,
                    fontSize,
                    MaximumTextOutlinePointsPerRun,
                    _cancellationToken));
            }
            _cancellationToken.ThrowIfCancellationRequested();
            List<List<OfficePoint>> contours = OfficeFontContours.Mutable(font.GetShapedTextContours(logicalText, run, x, y, fontSize));
            _cancellationToken.ThrowIfCancellationRequested();
            EnsureBoundedContourPoints(contours, MaximumTextOutlinePointsPerRun);
            return contours;
        }
        return GetBoundedTextContours(
            font,
            GetManagedTextFallback(text, font, resolvedDirection).Text,
            x,
            y,
            fontSize);
    }

    // Outlines built by the TrueType and CFF readers belong to the run that requested them. Another font program could keep the
    // lists it returned, and an ink observer keeps the ones it was given.
    private void ReleasePaintedContours(List<List<OfficePoint>> contours, IOfficeFontProgram font) {
        if (font is OfficeTrueTypeFont or OfficeOpenTypeCffFont && _textInkObserver == null) OfficeContourPool.Release(contours);
    }

    private bool TryGetResolvedColorTextContours(
        string text,
        IOfficeFontProgram font,
        double x,
        double y,
        double fontSize,
        OfficeTextFeatureSettings? featureSettings,
        string? fontPalette,
        OfficeColor foreground,
        out List<OfficeColorGlyphContours> layers,
        OfficeTextDirection direction = OfficeTextDirection.Auto) {
        layers = new List<OfficeColorGlyphContours>();
        if (font is not OfficeTrueTypeFont trueType || !trueType.HasPaintedColorGlyphs) return false;
        OfficeTextDirection resolvedDirection = ResolveTextDirection(text, direction);
        if (TryGetShapedTextRun(text, font, featureSettings, resolvedDirection, out OfficeTextShapingResult run)) {
            return trueType.TryGetShapedColorTextContours(
                OfficeArabicTextShaper.ToLogicalText(text),
                run,
                x,
                y,
                fontSize,
                fontPalette,
                foreground,
                MaximumTextOutlinePointsPerRun,
                _cancellationToken,
                out layers);
        }
        return trueType.TryGetColorTextContours(
            GetManagedTextFallback(text, font, resolvedDirection).Text,
            x,
            y,
            fontSize,
            fontPalette,
            foreground,
            MaximumTextOutlinePointsPerRun,
            _cancellationToken,
            out layers);
    }

    private List<List<OfficePoint>> GetBoundedTextContours(
        IOfficeFontProgram font,
        string text,
        double x,
        double y,
        double fontSize) {
        if (font is IOfficeCffBoundedFontProgram cff) {
            return OfficeFontContours.Mutable(cff.GetTextContoursBounded(
                text,
                x,
                y,
                fontSize,
                MaximumTextOutlinePointsPerRun,
                _cancellationToken,
                _cffOperationBudget));
        }
        if (font is IOfficeBoundedFontProgram bounded) {
            return OfficeFontContours.Mutable(bounded.GetTextContoursBounded(
                text,
                x,
                y,
                fontSize,
                MaximumTextOutlinePointsPerRun,
                _cancellationToken));
        }
        _cancellationToken.ThrowIfCancellationRequested();
        List<List<OfficePoint>> contours = OfficeFontContours.Mutable(font.GetTextContours(text, x, y, fontSize));
        _cancellationToken.ThrowIfCancellationRequested();
        EnsureBoundedContourPoints(contours, MaximumTextOutlinePointsPerRun);
        return contours;
    }

    private static void EnsureBoundedContourPoints(
        IEnumerable<List<OfficePoint>> contours,
        int maximumPointCount) {
        int pointCount = 0;
        foreach (List<OfficePoint> contour in contours) {
            if (contour.Count > maximumPointCount - pointCount) {
                throw OfficeFontOutlineLimit.Exceeded(maximumPointCount);
            }
            pointCount += contour.Count;
        }
    }

    private OfficeManagedTextFallback GetManagedTextFallback(string text, IOfficeFontProgram font,
        OfficeTextDirection direction = OfficeTextDirection.Auto) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (PreservePaintedGlyphOrder) return new OfficeManagedTextFallback(text, used: false, incomplete: false);
        OfficeTextDirection resolvedDirection = ResolveTextDirection(text, direction);
        var key = new ShapedTextKey(text, font, direction: resolvedDirection);
        Dictionary<ShapedTextKey, OfficeManagedTextFallback> cache =
            _managedTextCache ??= new Dictionary<ShapedTextKey, OfficeManagedTextFallback>();
        if (cache.TryGetValue(key, out OfficeManagedTextFallback cached)) {
            if (_capturesTextPaint && (cached.Used || cached.Incomplete)) ReportTextShapingFallback(cached.Incomplete);
            return cached;
        }

        OfficeManagedTextFallback fallback = OfficeManagedTextShaper.Resolve(
            text,
            font,
            resolvedDirection,
            _cancellationToken);
        if (fallback.Used || fallback.Incomplete) ReportTextShapingFallback(fallback.Incomplete);
        if (cache.Count >= MaxShapedTextCacheEntries) cache.Clear();
        cache[key] = fallback;
        return fallback;
    }

    private static OfficeTextDirection ResolveTextDirection(string text, OfficeTextDirection direction) =>
        direction == OfficeTextDirection.Auto
            ? OfficeTextElements.ResolveBaseDirection(OfficeArabicTextShaper.ToLogicalText(text))
            : direction;

    private void ReportTextShapingFallback(bool incomplete) {
        if (_capturesTextPaint) {
            _capturedShapingFallback = true;
            _capturedIncompleteShaping |= incomplete;
            return;
        }
        if (_diagnosticSink == null || HasTextShapingFallbackDiagnostic(_diagnosticSink, _diagnosticSource)) return;
        if (incomplete) {
            if (_reportedIncompleteTextShapingFallback) return;
            _reportedIncompleteTextShapingFallback = true;
        } else {
            if (_reportedBoundedTextShapingFallback) return;
            _reportedBoundedTextShapingFallback = true;
        }
        ReportTextShapingFallback(_diagnosticSink, _diagnosticSource, incomplete);
    }

    /// <summary>Warns once per source that a built-in fallback placed the text instead of an OpenType shaper.</summary>
    internal static void ReportTextShapingFallback(ICollection<OfficeDiagnostic>? sink, string? source, bool incomplete) {
        if (sink == null || HasTextShapingFallbackDiagnostic(sink, source)) return;
        sink.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            OfficeImageExportDiagnosticCodes.TextShapingFallback,
            incomplete
                ? "Rendered complex text with a bounded fallback that cannot provide complete OpenType shaping or Unicode bidi behavior. Supply TextShapingProvider for premium script fidelity."
                : "Rendered complex text with the dependency-free Arabic-script and bidirectional fallback. Supply TextShapingProvider for full OpenType shaping.",
            source,
            OfficeConversionLossKind.Approximation));
    }

    private static bool HasTextShapingFallbackDiagnostic(ICollection<OfficeDiagnostic> sink, string? source) {
        foreach (OfficeDiagnostic diagnostic in sink) {
            if (diagnostic.Code == OfficeImageExportDiagnosticCodes.TextShapingFallback &&
                string.Equals(diagnostic.Location, source, StringComparison.Ordinal)) {
                return true;
            }
        }
        return false;
    }

    private readonly struct ShapedTextKey : IEquatable<ShapedTextKey> {
        internal ShapedTextKey(string text, IOfficeFontProgram font, OfficeTextFeatureSettings? featureSettings = null, OfficeTextDirection direction = OfficeTextDirection.Auto) {
            Text = text;
            Font = font;
            FeatureSettings = featureSettings ?? OfficeTextFeatureSettings.Default;
            Direction = direction;
        }

        private string Text { get; }
        private IOfficeFontProgram Font { get; }
        private OfficeTextFeatureSettings FeatureSettings { get; }
        private OfficeTextDirection Direction { get; }

        public bool Equals(ShapedTextKey other) =>
            ReferenceEquals(Font, other.Font) &&
            Direction == other.Direction &&
            FeatureSettings.Equals(other.FeatureSettings) &&
            string.Equals(Text, other.Text, StringComparison.Ordinal);

        public override bool Equals(object? obj) =>
            obj is ShapedTextKey other && Equals(other);

        public override int GetHashCode() {
            unchecked {
                return (StringComparer.Ordinal.GetHashCode(Text) * 397) ^
                       RuntimeHelpers.GetHashCode(Font) ^ FeatureSettings.GetHashCode() ^ (int)Direction;
            }
        }
    }
}
