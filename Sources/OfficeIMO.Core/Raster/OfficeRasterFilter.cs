namespace OfficeIMO.Drawing;

/// <summary>A pixel filter applied with <see cref="OfficeRasterImage.Apply"/>.</summary>
/// <remarks>
/// Create filters with the static methods; a filter can be applied to any number of images. Arguments are checked when the
/// filter is applied. Color filters keep straight alpha unless they change opacity or apply a color matrix; neighborhood
/// filters work on premultiplied alpha so hidden color does not bleed into visible pixels.
/// </remarks>
public sealed class OfficeRasterFilter {
    private readonly Func<OfficeRasterImage, CancellationToken, OfficeRasterImage> _apply;

    private OfficeRasterFilter(string name, Func<OfficeRasterImage, CancellationToken, OfficeRasterImage> apply) {
        Name = name;
        _apply = apply;
    }

    /// <summary>Filter name, for diagnostics.</summary>
    public string Name { get; }

    /// <inheritdoc />
    public override string ToString() => Name;

    internal OfficeRasterImage Apply(OfficeRasterImage source, CancellationToken cancellationToken) => _apply(source, cancellationToken);

    /// <summary>Scales color channels; one leaves them unchanged.</summary>
    public static OfficeRasterFilter Brightness(double amount = 1D) => new(nameof(Brightness), (s, t) => OfficeRasterFilters.Brightness(s, amount, t));
    /// <summary>Scales contrast around the channel midpoint; one leaves it unchanged.</summary>
    public static OfficeRasterFilter Contrast(double amount = 1D) => new(nameof(Contrast), (s, t) => OfficeRasterFilters.Contrast(s, amount, t));
    /// <summary>Scales saturation; zero is grayscale and one leaves it unchanged.</summary>
    public static OfficeRasterFilter Saturate(double amount = 1D) => new(nameof(Saturate), (s, t) => OfficeRasterFilters.Saturate(s, amount, t));
    /// <summary>Scales HSL lightness, keeping hue and saturation; one leaves it unchanged.</summary>
    public static OfficeRasterFilter Lightness(double amount = 1D) => new(nameof(Lightness), (s, t) => OfficeRasterFilters.Lightness(s, amount, t));
    /// <summary>Multiplies alpha by an amount between zero and one; one leaves it unchanged.</summary>
    public static OfficeRasterFilter Opacity(double amount = 1D) => new(nameof(Opacity), (s, t) => OfficeRasterFilters.Opacity(s, amount, t));
    /// <summary>Rotates hue by an angle in degrees.</summary>
    public static OfficeRasterFilter Hue(double degrees) => new(nameof(Hue), (s, t) => OfficeRasterFilters.Hue(s, degrees, t));
    /// <summary>Inverts color channels and keeps alpha.</summary>
    public static OfficeRasterFilter Invert() => new(nameof(Invert), OfficeRasterFilters.Invert);
    /// <summary>Converts to gray with the selected luminance weights.</summary>
    public static OfficeRasterFilter Grayscale(OfficeRasterGrayscaleMode mode = OfficeRasterGrayscaleMode.Bt709) =>
        new(nameof(Grayscale), (s, t) => OfficeRasterFilters.Grayscale(s, mode, t));
    /// <summary>Produces black or white against a BT.709 luminance threshold between zero and one, keeping alpha.</summary>
    public static OfficeRasterFilter Threshold(double threshold = .5D) => new(nameof(Threshold), (s, t) => OfficeRasterFilters.Threshold(s, threshold, t));
    /// <summary>Applies an affine color transform.</summary>
    public static OfficeRasterFilter ColorMatrix(OfficeRasterColorMatrix matrix) {
        ArgumentNullException.ThrowIfNull(matrix);
        return new(nameof(ColorMatrix), (s, t) => OfficeRasterFilters.ColorMatrix(s, matrix, t));
    }
    /// <summary>Applies a sepia tone; one is the full effect.</summary>
    public static OfficeRasterFilter Sepia(double amount = 1D) => new(nameof(Sepia), (s, t) => OfficeRasterFilters.Sepia(s, amount, t));
    /// <summary>Blends the outer elliptical region toward a color, keeping the center; one is the full effect.</summary>
    public static OfficeRasterFilter Vignette(OfficeColor? color = null, double amount = 1D) =>
        new(nameof(Vignette), (s, t) => OfficeRasterFilters.Vignette(s, color, amount, t));
    /// <summary>Applies the Kodachrome color preset.</summary>
    public static OfficeRasterFilter Kodachrome() => new(nameof(Kodachrome), OfficeRasterFilters.Kodachrome);
    /// <summary>Applies the Lomograph color preset.</summary>
    public static OfficeRasterFilter Lomograph() => new(nameof(Lomograph), OfficeRasterFilters.Lomograph);
    /// <summary>Applies the Polaroid color preset.</summary>
    public static OfficeRasterFilter Polaroid() => new(nameof(Polaroid), OfficeRasterFilters.Polaroid);
    /// <summary>Blurs with a Gaussian kernel of the given standard deviation in pixels.</summary>
    public static OfficeRasterFilter GaussianBlur(double sigma = 3D) => new(nameof(GaussianBlur), (s, t) => OfficeRasterFilters.GaussianBlur(s, sigma, t));
    /// <summary>Sharpens with an unsharp Gaussian kernel of the given standard deviation in pixels.</summary>
    public static OfficeRasterFilter GaussianSharpen(double sigma = 3D) => new(nameof(GaussianSharpen), (s, t) => OfficeRasterFilters.GaussianSharpen(s, sigma, t));
    /// <summary>Blurs with a box kernel of the given radius in pixels.</summary>
    public static OfficeRasterFilter BoxBlur(int radius = 7) => new(nameof(BoxBlur), (s, t) => OfficeRasterFilters.BoxBlur(s, radius, t));
    /// <summary>Blurs with a circular aperture of the given radius in pixels, in a gamma-adjusted channel space.</summary>
    public static OfficeRasterFilter BokehBlur(int radius = 5, double gamma = 3D) => new(nameof(BokehBlur), (s, t) => OfficeRasterFilters.BokehBlur(s, radius, gamma, t));
    /// <summary>Applies an odd-sized row-major convolution kernel with clamped edges.</summary>
    /// <param name="kernel">Row-major weights; copied when the filter is created.</param>
    /// <param name="kernelWidth">Odd kernel width.</param>
    /// <param name="kernelHeight">Odd kernel height.</param>
    /// <param name="normalize">Divides the weights by their positive sum and filters alpha; otherwise uses them as given and keeps alpha.</param>
    public static OfficeRasterFilter Convolve(double[] kernel, int kernelWidth, int kernelHeight, bool normalize = true) {
        ArgumentNullException.ThrowIfNull(kernel);
        double[] copy = (double[])kernel.Clone();
        return new(nameof(Convolve), (s, t) => OfficeRasterFilters.Convolve(s, copy, kernelWidth, kernelHeight, normalize, t));
    }
    /// <summary>Replaces each block of the given size with its average color.</summary>
    public static OfficeRasterFilter Pixelate(int size = 4) => new(nameof(Pixelate), (s, t) => OfficeRasterFilters.Pixelate(s, size, t));
    /// <summary>Applies an oil-paint effect: <paramref name="levels"/> luminance buckets in a square brush <paramref name="brushSize"/> pixels wide.</summary>
    public static OfficeRasterFilter OilPaint(int levels = 10, int brushSize = 15) => new(nameof(OilPaint), (s, t) => OfficeRasterFilters.OilPaint(s, levels, brushSize, t));
    /// <summary>Thresholds each pixel against the mean of its neighbors within a pixel radius, with a relative contrast between zero and one.</summary>
    public static OfficeRasterFilter AdaptiveThreshold(int radius = 15, double contrast = .15D) =>
        new(nameof(AdaptiveThreshold), (s, t) => OfficeRasterFilters.AdaptiveThreshold(s, radius, contrast, t));
    /// <summary>Equalizes the luminance histogram, keeping alpha and approximate hue.</summary>
    public static OfficeRasterFilter HistogramEqualization() => new(nameof(HistogramEqualization), OfficeRasterFilters.HistogramEqualization);
    /// <summary>Reduces to black and white with four-by-four ordered (Bayer) dithering, keeping alpha.</summary>
    public static OfficeRasterFilter Dither() => new(nameof(Dither), OfficeRasterFilters.Dither);
}
