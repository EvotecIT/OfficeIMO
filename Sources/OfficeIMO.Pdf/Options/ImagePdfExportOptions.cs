using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Settings for converting images to a PDF with one page per image.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF. The conversion formats no culture-dependent values
/// and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ImagePdfExportOptions : OfficeOutputOptions {
    /// <summary>Maximum encoded bytes accepted from each image source. Defaults to 128 MiB.</summary>
    public long MaxEncodedImageBytes { get; set; } = PdfImageInput.DefaultMaximumEncodedBytes;

    /// <summary>
    /// Optional fixed paper size. When omitted, each page uses the image physical dimensions derived from its DPI.
    /// Images without usable dimensions fall back to <see cref="FallbackPageSize"/>.
    /// </summary>
    public OfficePageSize? FixedPageSize { get; set; }

    /// <summary>Fallback paper size for an image whose physical dimensions cannot be determined.</summary>
    public OfficePageSize FallbackPageSize { get; set; } = OfficePageSizes.A4;

    /// <summary>Automatically rotates a fixed or fallback paper size to match the image orientation.</summary>
    public bool AutoOrientPage { get; set; } = true;

    /// <summary>Uniform physical page margin.</summary>
    public OfficeLength Margin { get; set; }

    /// <summary>How each image is fitted into the printable page rectangle.</summary>
    public OfficeImageFit Fit { get; set; } = OfficeImageFit.Contain;

    /// <summary>Maximum physical page width or height.</summary>
    public OfficeLength MaxPageDimension { get; set; } = OfficeLength.Points(14_400D);

    /// <summary>Returns an independent copy of these settings.</summary>
    public ImagePdfExportOptions Clone() => (ImagePdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ImagePdfExportOptions {
            MaxEncodedImageBytes = MaxEncodedImageBytes,
            FixedPageSize = FixedPageSize,
            FallbackPageSize = FallbackPageSize,
            AutoOrientPage = AutoOrientPage,
            Margin = Margin,
            Fit = Fit,
            MaxPageDimension = MaxPageDimension
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Image to PDF");
        if (Progress != null) throw new ArgumentException("Image to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        PdfImageInput.ValidateMaximum(MaxEncodedImageBytes);
        if (Margin.ToEmus() < 0) {
            throw new ArgumentOutOfRangeException(nameof(Margin));
        }
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on net472.
        if (!Enum.IsDefined(typeof(OfficeImageFit), Fit)) throw new ArgumentOutOfRangeException(nameof(Fit));
#pragma warning restore CA2263
        if (MaxPageDimension.ToEmus() <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxPageDimension));
        }
        ValidatePageSize(FallbackPageSize, nameof(FallbackPageSize), validatePrintableArea: false);
        if (FixedPageSize.HasValue) ValidatePageSize(FixedPageSize.Value, nameof(FixedPageSize), validatePrintableArea: true);
    }

    internal static ImagePdfExportOptions CreateEffective(ImagePdfExportOptions? options) {
        ImagePdfExportOptions effective = options?.Clone() ?? new ImagePdfExportOptions();
        effective.Validate();
        return effective;
    }

    private void ValidatePageSize(OfficePageSize size, string name, bool validatePrintableArea) {
        if (size.Width > MaxPageDimension || size.Height > MaxPageDimension) {
            throw new ArgumentOutOfRangeException(name, $"Page dimensions cannot exceed {MaxPageDimension.ToPoints():N0} points.");
        }
        if (validatePrintableArea && (size.Width.ToPoints() <= Margin.ToPoints() * 2D || size.Height.ToPoints() <= Margin.ToPoints() * 2D)) {
            throw new ArgumentException("Page margins leave no printable image area.", name);
        }
    }
}
