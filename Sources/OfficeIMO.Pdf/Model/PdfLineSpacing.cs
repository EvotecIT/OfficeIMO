namespace OfficeIMO.Pdf;

/// <summary>Line spacing resolved for PDF layout, including imported baseline and grid metrics.</summary>
internal sealed class PdfLineSpacing {
    internal const double DefaultNaturalMultiplier = 1.4D;

    internal PdfLineSpacing(OfficeLineSpacing value, double naturalMultiplier = DefaultNaturalMultiplier) {
        if (value.MultipleValue == 0D || (value.Rule == OfficeLineSpacingRule.Exact && value.Height == OfficeLength.Zero))
            throw new System.ArgumentOutOfRangeException(nameof(value), "PDF line multiples and exact line heights must be positive.");
        ValidateNaturalMultiplier(naturalMultiplier);
        Value = value;
        NaturalMultiplier = value.Rule switch {
            OfficeLineSpacingRule.Multiple => value.MultipleValue!.Value,
            OfficeLineSpacingRule.Exact => 1D,
            _ => naturalMultiplier
        };
    }

    internal static void ValidateNaturalMultiplier(double naturalMultiplier) {
        if (naturalMultiplier <= 0D || double.IsNaN(naturalMultiplier) || double.IsInfinity(naturalMultiplier))
            throw new System.ArgumentOutOfRangeException(nameof(naturalMultiplier), "Natural line height must be a positive finite multiplier.");
    }

    internal OfficeLineSpacing Value { get; }
    internal OfficeLineSpacingRule Rule => Value.Rule;
    internal double? MultipleValue => Value.MultipleValue;
    internal OfficeLength? Height => Value.Height;
    internal double NaturalMultiplier { get; }

    internal static PdfLineSpacing Multiple(double multiplier) => new(OfficeLineSpacing.Multiple(multiplier));
    internal static PdfLineSpacing Exact(OfficeLength height) => new(OfficeLineSpacing.Exact(height));
    internal static PdfLineSpacing AtLeast(OfficeLength height, double naturalMultiplier = DefaultNaturalMultiplier) =>
        new(OfficeLineSpacing.AtLeast(height), naturalMultiplier);

    internal bool IsExact => Rule == OfficeLineSpacingRule.Exact;

    // Document formats may position a baseline in the font's natural line box
    // rather than align its ascender to the top. Keep this independent of the
    // requested multiple, which changes advance but not that initial box.
    internal double? FontLineBoxMultiplier { get; private init; }

    // Some document formats place exact-height text at a fixed point offset
    // within the authored line box, independent of the visible run sizes.
    internal double? FixedLineBoxBaselineOffset { get; private init; }

    // A document line grid constrains natural line boxes before applying
    // multiple or minimum spacing. Exact spacing bypasses the grid.
    internal double? LineGridPitch { get; private init; }
    internal PdfFontLineAlignment FontAlignment { get; private init; }

    // Word's WordPerfect-compatible line height: each run's natural line box is its font
    // size plus this leading, or the font size alone for a fixed-pitch font, instead of
    // the font's own line metrics.
    internal double? FixedFontLeading { get; private init; }

    internal PdfLineSpacing WithNaturalMultiplier(double multiplier) =>
        new(Value, multiplier) {
            FontLineBoxMultiplier = FontLineBoxMultiplier, FixedLineBoxBaselineOffset = FixedLineBoxBaselineOffset, LineGridPitch = LineGridPitch,
            FontAlignment = FontAlignment, FontAlignmentPointsPerPixel = FontAlignmentPointsPerPixel, FixedFontLeading = FixedFontLeading
        };

    internal PdfLineSpacing WithFixedFontLeading(double leading) =>
        new(Value, NaturalMultiplier) {
            FontLineBoxMultiplier = FontLineBoxMultiplier, FixedLineBoxBaselineOffset = FixedLineBoxBaselineOffset, LineGridPitch = LineGridPitch,
            FontAlignment = FontAlignment, FontAlignmentPointsPerPixel = FontAlignmentPointsPerPixel, FixedFontLeading = leading
        };

    /// <summary>The natural box of one run under <see cref="FixedFontLeading"/>.</summary>
    internal double GetFixedFontLineBox(double fontSize, bool fixedPitch) => fontSize + (fixedPitch ? 0D : FixedFontLeading ?? 0D);

    /// <summary>The advance of one run under <see cref="FixedFontLeading"/>, keeping the requested multiple and minimum.</summary>
    internal double GetFixedFontAdvance(double fontSize, bool fixedPitch) {
        double box = GetFixedFontLineBox(fontSize, fixedPitch);
        if (Rule == OfficeLineSpacingRule.AtLeast) return System.Math.Max(Height.GetValueOrDefault().ToPoints(), box);
        return FontLineBoxMultiplier is double natural && natural > 0D ? box * MultipleValue.GetValueOrDefault() / natural : box;
    }
    internal double FontAlignmentPointsPerPixel { get; private init; }

    internal PdfLineSpacing WithFontAlignment(PdfFontLineAlignment alignment, double pointsPerPixel) {
        if (pointsPerPixel <= 0D || double.IsNaN(pointsPerPixel) || double.IsInfinity(pointsPerPixel))
            throw new System.ArgumentOutOfRangeException(nameof(pointsPerPixel));
        return new(Value, NaturalMultiplier) {
            FontLineBoxMultiplier = FontLineBoxMultiplier, FixedLineBoxBaselineOffset = FixedLineBoxBaselineOffset,
            LineGridPitch = LineGridPitch, FontAlignment = alignment, FontAlignmentPointsPerPixel = pointsPerPixel, FixedFontLeading = FixedFontLeading
        };
    }

    internal PdfLineSpacing WithLineGrid(double pitch) {
        if (pitch <= 0D || double.IsNaN(pitch) || double.IsInfinity(pitch))
            throw new System.ArgumentOutOfRangeException(nameof(pitch));
        return new(Value, NaturalMultiplier) {
            FontLineBoxMultiplier = FontLineBoxMultiplier, FixedLineBoxBaselineOffset = FixedLineBoxBaselineOffset,
            LineGridPitch = IsExact ? null : pitch,
            FontAlignment = FontAlignment, FontAlignmentPointsPerPixel = FontAlignmentPointsPerPixel, FixedFontLeading = FixedFontLeading
        };
    }

    internal PdfLineSpacing WithFixedLineBoxBaseline(double baselineOffset) {
        if (!IsExact || baselineOffset < 0D || double.IsNaN(baselineOffset) || double.IsInfinity(baselineOffset))
            throw new System.ArgumentOutOfRangeException(nameof(baselineOffset), "A fixed line-box baseline requires exact spacing and a finite non-negative offset.");
        return new(Value, NaturalMultiplier) {
            FontLineBoxMultiplier = FontLineBoxMultiplier, FixedLineBoxBaselineOffset = baselineOffset, LineGridPitch = LineGridPitch,
            FontAlignment = FontAlignment, FontAlignmentPointsPerPixel = FontAlignmentPointsPerPixel, FixedFontLeading = FixedFontLeading
        };
    }

    internal PdfLineSpacing WithFontLineBoxBaseline(double naturalMultiplier) =>
        new(Value, NaturalMultiplier) {
            FontLineBoxMultiplier = naturalMultiplier, FixedLineBoxBaselineOffset = FixedLineBoxBaselineOffset, LineGridPitch = LineGridPitch,
            FontAlignment = FontAlignment, FontAlignmentPointsPerPixel = FontAlignmentPointsPerPixel, FixedFontLeading = FixedFontLeading
        };

    internal double GetAdvance(double fontSize) => LineGridPitch.HasValue && !IsExact
        ? GetGridAdvance(fontSize * (FontLineBoxMultiplier ?? NaturalMultiplier)) : Rule switch {
        OfficeLineSpacingRule.Exact => Height.GetValueOrDefault().ToPoints(),
        OfficeLineSpacingRule.AtLeast => System.Math.Max(Height.GetValueOrDefault().ToPoints(), fontSize * NaturalMultiplier),
        _ => fontSize * MultipleValue.GetValueOrDefault()
    };

    internal double GetGridNaturalHeight(double naturalHeight) => LineGridPitch is double pitch
        ? System.Math.Ceiling(System.Math.Max(0D, naturalHeight) / pitch - 1e-9D) * pitch : naturalHeight;

    internal double GetGridAdvance(double naturalHeight) => System.Math.Max(GetGridNaturalHeight(naturalHeight),
        Rule == OfficeLineSpacingRule.AtLeast ? Height.GetValueOrDefault().ToPoints() : LineGridPitch!.Value * MultipleValue.GetValueOrDefault() / (FontLineBoxMultiplier ?? NaturalMultiplier));

    internal double GetGridBaselineExpansion(double naturalHeight) {
        double gridHeight = GetGridNaturalHeight(naturalHeight);
        return Rule == OfficeLineSpacingRule.AtLeast
            ? (gridHeight - naturalHeight) / 2D + System.Math.Max(0D, Height.GetValueOrDefault().ToPoints() - gridHeight)
            : (GetGridAdvance(naturalHeight) - naturalHeight) / 2D;
    }
}
