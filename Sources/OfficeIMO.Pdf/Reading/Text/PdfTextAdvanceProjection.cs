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

    /// <summary>Retains measured offsets when logical text trims leading whitespace from a painted run.</summary>
    internal static double[]? GetLeadingTrimmedBoundaries(string painted, string text,
        IReadOnlyList<double> advances, double direction) {
        if (advances.Count != painted.Length || text.Length == 0) return null;
        int start = 0;
        while (start < painted.Length && char.IsWhiteSpace(painted[start])) start++;
        int end = painted.Length;
        while (end > start && char.IsWhiteSpace(painted[end - 1])) end--;
        if (start == 0 || end - start != text.Length ||
            string.CompareOrdinal(painted, start, text, 0, text.Length) != 0) return null;

        var boundaries = new double[text.Length + 1];
        double position = 0D;
        for (int index = 0; index < end; index++) {
            position += advances[index] * direction;
            if (!IsFinite(position)) return null;
            if (index + 1 >= start) boundaries[index + 1 - start] = position;
        }
        return boundaries[boundaries.Length - 1] > boundaries[0] ? boundaries : null;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
