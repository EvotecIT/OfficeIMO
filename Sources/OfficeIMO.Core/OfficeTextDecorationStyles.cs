namespace OfficeIMO.Drawing;

/// <summary>Reduces every text decoration style to the patterns the shared renderers draw.</summary>
internal static class OfficeTextDecorationStyles {
    /// <summary>
    /// Returns the drawn pattern: <see cref="OfficeTextDecorationStyle.Single"/>, <see cref="OfficeTextDecorationStyle.Double"/>,
    /// <see cref="OfficeTextDecorationStyle.Dotted"/>, <see cref="OfficeTextDecorationStyle.Dashed"/>,
    /// <see cref="OfficeTextDecorationStyle.Wavy"/>, <see cref="OfficeTextDecorationStyle.Words"/> or
    /// <see cref="OfficeTextDecorationStyle.None"/>. Heavy variants keep their pattern and draw thicker.
    /// </summary>
    internal static OfficeTextDecorationStyle Pattern(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.Thick or OfficeTextDecorationStyle.SingleAccounting => OfficeTextDecorationStyle.Single,
        OfficeTextDecorationStyle.DoubleAccounting => OfficeTextDecorationStyle.Double,
        OfficeTextDecorationStyle.DottedHeavy => OfficeTextDecorationStyle.Dotted,
        OfficeTextDecorationStyle.DashedHeavy or OfficeTextDecorationStyle.DashedLong or OfficeTextDecorationStyle.DashedLongHeavy
            or OfficeTextDecorationStyle.DotDash or OfficeTextDecorationStyle.DotDashHeavy
            or OfficeTextDecorationStyle.DotDotDash or OfficeTextDecorationStyle.DotDotDashHeavy => OfficeTextDecorationStyle.Dashed,
        OfficeTextDecorationStyle.WavyHeavy or OfficeTextDecorationStyle.WavyDouble => OfficeTextDecorationStyle.Wavy,
        _ => style
    };

    /// <summary>Multiplier applied to the normal decoration thickness.</summary>
    internal static double ThicknessScale(OfficeTextDecorationStyle style) => style switch {
        OfficeTextDecorationStyle.Thick or OfficeTextDecorationStyle.DottedHeavy or OfficeTextDecorationStyle.DashedHeavy
            or OfficeTextDecorationStyle.DashedLongHeavy or OfficeTextDecorationStyle.DotDashHeavy
            or OfficeTextDecorationStyle.DotDotDashHeavy or OfficeTextDecorationStyle.WavyHeavy => 2D,
        _ => 1D
    };

    /// <summary>Whether the value is a defined style.</summary>
    internal static bool IsDefined(OfficeTextDecorationStyle style) =>
        style >= OfficeTextDecorationStyle.None && style <= OfficeTextDecorationStyle.DoubleAccounting;
}
