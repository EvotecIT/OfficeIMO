namespace OfficeIMO.Pdf;

/// <summary>Projects signed text-space character advances onto a span's resolved baseline direction.</summary>
internal static class PdfTextAdvanceProjection {
    internal static bool TryGetResolvedBoundaries(PdfTextSpan span, out double[] boundaries) =>
        TryGetResolvedBoundariesCore(span, out boundaries, false, false, default, out _);

    internal static bool TryGetResolvedBoundaries(PdfTextSpan span,
        System.Threading.CancellationToken cancellationToken, out double[] boundaries) =>
        TryGetResolvedBoundariesCore(span, out boundaries, false, false, cancellationToken, out _);

    internal static bool TryGetResolvedDirection(PdfTextSpan span, System.Threading.CancellationToken cancellationToken,
        out double direction) =>
        TryGetResolvedBoundariesCore(span, out _, true, true, cancellationToken, out direction);

    /// <summary>Resolves the end boundary of a one-character span without allocating a boundary array.</summary>
    internal static bool TryGetSingleCharacterBoundary(PdfTextSpan span, out double endBoundary) {
        endBoundary = 0D;
        if (span.Text.Length != 1 || span.CharacterAdvances is not { Count: 1 } advances) return false;
        double advance = advances[0];
        double signedTotal = 0D + advance;
        if (!IsFinite(signedTotal) || !HasResolvedMovement(signedTotal, span.CharacterAdvanceDirection, allowStationaryGlyphOrigins: false))
            return false;
        double boundary = 0D + advance * ResolveDirectionSign(span.CharacterAdvanceDirection, signedTotal);
        if (!IsFinite(boundary)) return false;
        endBoundary = boundary;
        return true;
    }

    private static bool TryGetResolvedBoundariesCore(PdfTextSpan span, out double[] boundaries,
        bool allowStationaryGlyphOrigins, bool validateOnly, System.Threading.CancellationToken cancellationToken,
        out double directionSign) {
        directionSign = 0D;
        IReadOnlyList<double>? advances = span.CharacterAdvances;
        if (advances is null || advances.Count != span.Text.Length) {
            boundaries = Array.Empty<double>();
            return false;
        }

        double signedTotal = 0D;
        for (int i = 0; i < advances.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            double advance = advances[i];
            if (!IsFinite(advance)) {
                boundaries = Array.Empty<double>();
                return false;
            }
            signedTotal += advance;
            if (!IsFinite(signedTotal)) {
                boundaries = Array.Empty<double>();
                return false;
            }
        }
        // Rendering can retain overprinted glyphs when their painted widths are known.
        // Geometry consumers keep the conservative aggregate fallback for zero movement.
        if (!HasResolvedMovement(signedTotal, span.CharacterAdvanceDirection, allowStationaryGlyphOrigins)) {
            boundaries = Array.Empty<double>();
            return false;
        }

        // Parser-produced spans bind RotationDegrees to the painted baseline, independently
        // of spacing-inclusive movement. Older synthetic spans do not carry that direction,
        // so retain aggregate-direction normalization as their compatibility fallback.
        directionSign = ResolveDirectionSign(span.CharacterAdvanceDirection, signedTotal);
        boundaries = validateOnly ? Array.Empty<double>() : new double[advances.Count + 1];
        double boundary = 0D;
        for (int i = 0; i < advances.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            boundary += advances[i] * directionSign;
            if (!IsFinite(boundary)) {
                boundaries = Array.Empty<double>();
                return false;
            }
            if (!validateOnly) boundaries[i + 1] = boundary;
        }
        return true;
    }

    private static bool HasResolvedMovement(double signedTotal, double authoredDirection, bool allowStationaryGlyphOrigins) =>
        Math.Abs(signedTotal) > double.Epsilon || (allowStationaryGlyphOrigins && authoredDirection != 0D);

    private static double ResolveDirectionSign(double authoredDirection, double signedTotal) =>
        authoredDirection != 0D ? authoredDirection : signedTotal < 0D ? -1D : 1D;

    /// <summary>Maps logical characters to measured painted centers while retaining the original glyph movement.</summary>
    internal static double[]? GetSpacedPaintedGlyphCenters(string painted, string logical,
        IReadOnlyList<double> advances, IReadOnlyList<int> lengths, IReadOnlyList<double> widths, double direction,
        bool hasActualText) {
        if (advances.Count != painted.Length || lengths.Count != widths.Count) return null;
        if (hasActualText && logical != painted && widths.Count == 1 && IsFinite(widths[0]) && widths[0] > 0D
            && (logical.Length == 1 || logical.Length == 2 && char.IsSurrogatePair(logical, 0))) {
            return Enumerable.Repeat(widths[0] / 2D, logical.Length).ToArray();
        }
        var centers = new double[logical.Length];
        double origin = 0D;
        int source = 0;
        int target = 0;
        for (int glyph = 0; glyph < lengths.Count; glyph++) {
            int length = lengths[glyph];
            double center = origin + widths[glyph] / 2D;
            if (length <= 0 || length > painted.Length - source || !IsFinite(center) || widths[glyph] < 0D) return null;
            for (int i = 0; i < length; i++) {
                char character = painted[source];
                origin += advances[source++] * direction;
                if (char.IsWhiteSpace(character) && (target == logical.Length || !char.IsWhiteSpace(logical[target]))) continue;
                if (target == logical.Length || character != logical[target] &&
                    !(char.IsWhiteSpace(character) && char.IsWhiteSpace(logical[target]))) return null;
                centers[target++] = center;
            }
        }
        return source == painted.Length && target == logical.Length ? centers : null;
    }

    /// <summary>
    /// The measured offsets of text that lost white space of its painted run. A space kept for several covers all of them,
    /// and the first offset is where the text starts after white space at the front.
    /// </summary>
    internal static double[]? GetCollapsedBoundaries(string painted, string text, IReadOnlyList<double> advances, double direction) {
        if (advances.Count != painted.Length || text.Length == 0) return null;
        var boundaries = new double[text.Length + 1];
        double position = 0D;
        int target = 0;
        for (int source = 0; source < painted.Length; source++) {
            position += advances[source] * direction;
            if (!IsFinite(position)) return null;
            bool blank = char.IsWhiteSpace(painted[source]);
            if (target < text.Length && (blank ? char.IsWhiteSpace(text[target]) : text[target] == painted[source])) boundaries[++target] = position;
            else if (!blank) return null;
            else if (target < text.Length) boundaries[target] = position;
        }
        return target == text.Length && boundaries[target] > boundaries[0] ? boundaries : null;
    }

    /// <summary>The advances of text that lost white space inside or at the end of its painted run.</summary>
    internal static double[]? GetCollapsedAdvances(string painted, string text, IReadOnlyList<double>? advances) {
        if (advances == null || text.Length == 0 || text.Length >= painted.Length || char.IsWhiteSpace(painted[0]) ||
            GetCollapsedBoundaries(painted, text, advances, 1D) is not { } boundaries) return null;
        var collapsed = new double[text.Length];
        for (int index = 0; index < collapsed.Length; index++) collapsed[index] = boundaries[index + 1] - boundaries[index];
        return collapsed;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}

/// <summary>The painted glyph centers of a spaced or kerned run. Only links read them, so they are measured on first use.</summary>
internal sealed class PdfSpacedGlyphCenters {
    private string _painted;
    private string _logical;
    private IReadOnlyList<double> _advances;
    private readonly IReadOnlyList<int> _lengths;
    private IReadOnlyList<double> _widths;
    private readonly double _direction;
    private readonly bool _hasActualText;

    internal PdfSpacedGlyphCenters(string painted, string logical, IReadOnlyList<double> advances, IReadOnlyList<int> lengths,
        IReadOnlyList<double> widths, double direction, bool hasActualText) {
        _painted = painted;
        _logical = logical;
        _advances = advances;
        _lengths = lengths;
        _widths = widths;
        _direction = direction;
        _hasActualText = hasActualText;
    }

    /// <summary>Lets the evidence refer to equal values that the run and other runs of the read hold.</summary>
    internal void Share(PdfTextSpan.SharedData shared) {
        _painted = shared.Share(_painted);
        _logical = shared.Share(_logical);
        _advances = shared.Share(_advances)!;
        _widths = shared.Share(_widths)!;
    }

    /// <summary>One center for each character of the text, or null when the glyphs do not match it.</summary>
    internal double[]? Values => PdfTextAdvanceProjection.GetSpacedPaintedGlyphCenters(
        _painted, _logical, _advances, _lengths, _widths, _direction, _hasActualText);
}
