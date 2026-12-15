namespace OfficeIMO.Word;

public partial class WordImage {
    private const double CropPercentageUnits = 100000D;

    /// <summary>
    /// Gets or sets the source crop as fractions of the original image cut from each edge. The displayed frame keeps its size.
    /// Negative source margins stored in the document read as zero; <see cref="OfficeImageSourceCrop.None"/> removes the crop.
    /// </summary>
    public OfficeImageSourceCrop Crop {
        get => OfficeImageSourceCrop.FromClampedFractions(Fraction(CropLeftRatio), Fraction(CropTopRatio), Fraction(CropRightRatio), Fraction(CropBottomRatio));
        set {
            CropLeftRatio = value.Left > 0D ? value.Left : null;
            CropTopRatio = value.Top > 0D ? value.Top : null;
            CropRightRatio = value.Right > 0D ? value.Right : null;
            CropBottomRatio = value.Bottom > 0D ? value.Bottom : null;
        }
    }

    private static double Fraction(double? value) => value is double fraction && fraction > 0D ? Math.Min(fraction, 1D - OfficeImageSourceCrop.MinimumVisibleRatio) : 0D;

    /// <summary>Gets or sets the Top source crop as a fraction of the original image; one means its full dimension.</summary>
    /// <remarks>Negative fractions extend the source window. This changes the source window while retaining the displayed frame.</remarks>
    internal double? CropTopRatio {
        get => CropTopPercentage / CropPercentageUnits;
        set => CropTopPercentage = ToCropPercentage(value);
    }

    /// <summary>Gets or sets the Bottom source crop as a fraction of the original image; one means its full dimension.</summary>
    /// <remarks>Negative fractions extend the source window. This changes the source window while retaining the displayed frame.</remarks>
    internal double? CropBottomRatio {
        get => CropBottomPercentage / CropPercentageUnits;
        set => CropBottomPercentage = ToCropPercentage(value);
    }

    /// <summary>Gets or sets the Left source crop as a fraction of the original image; one means its full dimension.</summary>
    /// <remarks>Negative fractions extend the source window. This changes the source window while retaining the displayed frame.</remarks>
    internal double? CropLeftRatio {
        get => CropLeftPercentage / CropPercentageUnits;
        set => CropLeftPercentage = ToCropPercentage(value);
    }

    /// <summary>Gets or sets the Right source crop as a fraction of the original image; one means its full dimension.</summary>
    /// <remarks>Negative fractions extend the source window. This changes the source window while retaining the displayed frame.</remarks>
    internal double? CropRightRatio {
        get => CropRightPercentage / CropPercentageUnits;
        set => CropRightPercentage = ToCropPercentage(value);
    }

    private static int? ToCropPercentage(double? fraction) {
        if (!fraction.HasValue) return null;
        double percentage = Math.Round(fraction.Value * CropPercentageUnits, MidpointRounding.AwayFromZero);
        if (double.IsNaN(percentage) || double.IsInfinity(percentage) || percentage < int.MinValue || percentage > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(fraction), "The source crop must fit the DrawingML percentage range.");
        return checked((int)percentage);
    }

    private static double VisibleCropFraction(int? first, int? last) =>
        1D - (first ?? 0) / CropPercentageUnits - (last ?? 0) / CropPercentageUnits;

    private static bool IsPositiveFiniteCropValue(double value) => value > 0D && !double.IsInfinity(value);
}
