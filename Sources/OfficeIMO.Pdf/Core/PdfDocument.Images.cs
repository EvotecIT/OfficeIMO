using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>One image source used to create a PDF page.</summary>
public sealed class PdfImageDocumentSource {
    private readonly byte[] _bytes;

    /// <summary>Creates an image source from an encoded image payload.</summary>
    public PdfImageDocumentSource(byte[] bytes, string? name = null) {
        Guard.NotNull(bytes, nameof(bytes));
        if (bytes.Length == 0) throw new ArgumentException("Image bytes cannot be empty.", nameof(bytes));
        _bytes = (byte[])bytes!.Clone();
        Name = string.IsNullOrWhiteSpace(name) ? null : name!.Trim();
    }

    private PdfImageDocumentSource(byte[] bytes, string? name, bool takeOwnership) {
        _bytes = takeOwnership ? bytes : (byte[])bytes.Clone();
        Name = string.IsNullOrWhiteSpace(name) ? null : name!.Trim();
    }

    /// <summary>Optional source name used as PDF alternate text.</summary>
    public string? Name { get; }

    /// <summary>Returns a caller-owned copy of the encoded image payload.</summary>
    public byte[] GetBytes() => (byte[])_bytes.Clone();

    internal byte[] GetBytes(CancellationToken cancellationToken) {
        var copy = new byte[_bytes.Length];
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < _bytes.Length; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, _bytes.Length - offset);
            Buffer.BlockCopy(_bytes, offset, copy, offset, count);
        }
        return copy;
    }

    /// <summary>Creates an image source from a file snapshot.</summary>
    public static PdfImageDocumentSource FromFile(string path) =>
        FromFile(path, PdfImageInput.DefaultMaximumEncodedBytes);

    /// <summary>Creates an image source from a file snapshot within an encoded-byte limit. Document creation applies its own limit.</summary>
    public static PdfImageDocumentSource FromFile(string path, long maximumEncodedImageBytes) =>
        FromFile(path, maximumEncodedImageBytes, CancellationToken.None);

    internal static PdfImageDocumentSource FromFile(string path, long maximumEncodedImageBytes, CancellationToken cancellationToken) {
        byte[] bytes = PdfImageInput.ReadFile(path, maximumEncodedImageBytes, cancellationToken);
        if (bytes.Length == 0) throw new ArgumentException("Image bytes cannot be empty.", nameof(path));
        PdfImageInput.ValidateRasterContent(bytes, Path.GetFileName(path), cancellationToken);
        return new PdfImageDocumentSource(bytes, Path.GetFileName(path), takeOwnership: true);
    }

    internal long EncodedByteLength => _bytes.LongLength;
}

/// <summary>Options for creating one PDF page per source image.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfImageImportOptions {
    /// <summary>Rejects fidelity loss before returning PDF or writing its destination.</summary>
    public bool FailOnLoss { get; set; }
    /// <summary>Maximum encoded bytes accepted from each image source. Defaults to 128 MiB.</summary>
    public long MaximumEncodedImageBytes { get; set; } = PdfImageInput.DefaultMaximumEncodedBytes;

    /// <summary>
    /// Optional fixed paper size. When omitted, each page uses the image physical dimensions derived from its DPI.
    /// Images without usable dimensions fall back to <see cref="FallbackPageSize"/>.
    /// </summary>
    public PdfPageSize? FixedPageSize { get; set; }

    /// <summary>Fallback paper size for an image whose physical dimensions cannot be determined.</summary>
    public PdfPageSize FallbackPageSize { get; set; } = PdfPageSizes.A4;

    /// <summary>Automatically rotates a fixed or fallback paper size to match the image orientation.</summary>
    public bool AutoOrientPage { get; set; } = true;

    /// <summary>Uniform physical page margin.</summary>
    public OfficeLength Margin { get; set; }

    /// <summary>How each image is fitted into the printable page rectangle.</summary>
    public OfficeImageFit Fit { get; set; } = OfficeImageFit.Contain;

    /// <summary>Maximum physical page width or height.</summary>
    public OfficeLength MaximumPageDimension { get; set; } = OfficeLength.Points(14_400D);

    internal PdfImageImportOptions CloneAndValidate() {
        PdfImageInput.ValidateMaximum(MaximumEncodedImageBytes);
        if (Margin.ToEmus() < 0) {
            throw new ArgumentOutOfRangeException(nameof(Margin));
        }
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on net472.
        if (!Enum.IsDefined(typeof(OfficeImageFit), Fit)) throw new ArgumentOutOfRangeException(nameof(Fit));
#pragma warning restore CA2263
        if (MaximumPageDimension.ToEmus() <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaximumPageDimension));
        }
        ValidatePageSize(FallbackPageSize, nameof(FallbackPageSize), validatePrintableArea: false);
        if (FixedPageSize.HasValue) ValidatePageSize(FixedPageSize.Value, nameof(FixedPageSize), validatePrintableArea: true);
        return new PdfImageImportOptions {
            FailOnLoss = FailOnLoss,
            MaximumEncodedImageBytes = MaximumEncodedImageBytes,
            FixedPageSize = FixedPageSize,
            FallbackPageSize = FallbackPageSize,
            AutoOrientPage = AutoOrientPage,
            Margin = Margin,
            Fit = Fit,
            MaximumPageDimension = MaximumPageDimension
        };
    }

    private void ValidatePageSize(PdfPageSize size, string name, bool validatePrintableArea) {
        if (size.Width > MaximumPageDimension || size.Height > MaximumPageDimension) {
            throw new ArgumentOutOfRangeException(name, $"Page dimensions cannot exceed {MaximumPageDimension.ToPoints():N0} points.");
        }
        if (validatePrintableArea && (size.Width.ToPoints() <= Margin.ToPoints() * 2D || size.Height.ToPoints() <= Margin.ToPoints() * 2D)) {
            throw new ArgumentException("Page margins leave no printable image area.", name);
        }
    }
}

public sealed partial class PdfDocument {
    /// <summary>Creates one PDF page per image file in caller order.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<string> imagePaths,
        PdfImageImportOptions? options = null) {
        Guard.NotNull(imagePaths, nameof(imagePaths));
        PdfImageImportOptions effective = (options ?? new PdfImageImportOptions()).CloneAndValidate();
        return CreateFromImagesCore(imagePaths.Select(path => PdfImageDocumentSource.FromFile(path, effective.MaximumEncodedImageBytes)), effective, CancellationToken.None);
    }

    /// <summary>Creates one PDF page per image file in caller order with cooperative cancellation.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<string> imagePaths,
        PdfImageImportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(imagePaths, nameof(imagePaths));
        cancellationToken.ThrowIfCancellationRequested();
        PdfImageImportOptions effective = (options ?? new PdfImageImportOptions()).CloneAndValidate();
        return CreateFromImagesCore(
            imagePaths.Select(path => PdfImageDocumentSource.FromFile(path, effective.MaximumEncodedImageBytes, cancellationToken)),
            effective,
            cancellationToken);
    }

    /// <summary>Creates one PDF page per encoded image source in caller order.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<PdfImageDocumentSource> images,
        PdfImageImportOptions? options = null) {
        return CreateFromImages(images, options, CancellationToken.None);
    }

    /// <summary>Creates one PDF page per encoded image source in caller order with cooperative cancellation.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<PdfImageDocumentSource> images,
        PdfImageImportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(images, nameof(images));
        cancellationToken.ThrowIfCancellationRequested();
        PdfImageImportOptions effective = (options ?? new PdfImageImportOptions()).CloneAndValidate();
        return CreateFromImagesCore(images, effective, cancellationToken);
    }

    private static PdfDocument CreateFromImagesCore(
        IEnumerable<PdfImageDocumentSource> images,
        PdfImageImportOptions effective,
        CancellationToken cancellationToken) {
        var document = new PdfDocument(useThemeDefaults: false);
        int sourceCount = 0;
        foreach (PdfImageDocumentSource source in images) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source is null) throw new ArgumentException("Image sources cannot contain null entries.", nameof(images));
            PdfImageInput.EnsureWithinLimit(source.EncodedByteLength, effective.MaximumEncodedImageBytes);
            byte[] sourceBytes = source.GetBytes(cancellationToken);
            PreparedImage prepared = PrepareImageDocumentSource(sourceBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageSize pageSize = ResolveImagePageSize(prepared.Info, effective);
            double frameWidth = pageSize.Width.ToPoints() - effective.Margin.ToPoints() * 2D;
            double frameHeight = pageSize.Height.ToPoints() - effective.Margin.ToPoints() * 2D;
            string? alternativeText = string.IsNullOrWhiteSpace(source.Name) ? null : source.Name;
            OfficeImageFit placementFit = effective.FixedPageSize.HasValue
                ? effective.Fit
                : OfficeImageFit.Stretch;
            PdfCanvasImageResource imageResource = PdfCanvasImageResource.Create(prepared);

            document.AddComposedPage(page => page
                .Size(pageSize)
                .Margin(global::OfficeIMO.OfficeLength.Points(0D))
                .Canvas(canvas => canvas.ImageShared(
                    imageResource,
                    effective.Margin.ToPoints(),
                    effective.Margin.ToPoints(),
                    frameWidth,
                    frameHeight,
                    new PdfImageStyle { Fit = placementFit },
                    alternativeText: alternativeText)));
            sourceCount++;
        }
        if (sourceCount == 0) throw new ArgumentException("At least one image is required.", nameof(images));
        cancellationToken.ThrowIfCancellationRequested();
        return document;
    }

    internal static PreparedImage PrepareImageDocumentSource(
        byte[] sourceBytes,
        CancellationToken cancellationToken) => PrepareImageBytes(sourceBytes, cancellationToken);

    private static PdfPageSize ResolveImagePageSize(OfficeImageInfo info, PdfImageImportOptions options) {
        double dpiX = ResolveImageDpi(info.DpiX);
        double dpiY = ResolveImageDpi(info.DpiY);
        bool isLandscape = info.Width > 0 && info.Height > 0 &&
            info.Width / dpiX > info.Height / dpiY;
        PdfPageSize pageSize;
        if (options.FixedPageSize.HasValue) {
            pageSize = options.FixedPageSize.Value;
        } else if (info.Width > 0 && info.Height > 0) {
            double width = info.Width * 72D / dpiX;
            double height = info.Height * 72D / dpiY;
            double maximumContentDimension = options.MaximumPageDimension.ToPoints() - options.Margin.ToPoints() * 2D;
            if (maximumContentDimension <= 0D) {
                throw new ArgumentException("Page margins leave no printable image area.", nameof(options));
            }
            double scale = Math.Min(1D, maximumContentDimension / Math.Max(width, height));
            pageSize = new PdfPageSize(OfficeIMO.OfficeLength.Points(width * scale + options.Margin.ToPoints() * 2D),OfficeIMO.OfficeLength.Points(height * scale + options.Margin.ToPoints() * 2D));
            return pageSize;
        } else {
            pageSize = options.FallbackPageSize;
        }

        if (options.AutoOrientPage) pageSize = isLandscape ? pageSize.Landscape() : pageSize.Portrait();
        if (pageSize.Width.ToPoints() > options.MaximumPageDimension.ToPoints() || pageSize.Height.ToPoints() > options.MaximumPageDimension.ToPoints()) {
            throw new ArgumentOutOfRangeException(nameof(options), "Resolved page dimensions exceed the configured maximum.");
        }
        if (pageSize.Width.ToPoints() <= options.Margin.ToPoints() * 2D || pageSize.Height.ToPoints() <= options.Margin.ToPoints() * 2D) {
            throw new ArgumentException("Page margins leave no printable image area.", nameof(options));
        }
        return pageSize;
    }

    private static double ResolveImageDpi(double dpi) =>
        dpi >= 10D && !double.IsNaN(dpi) && !double.IsInfinity(dpi) ? dpi : 96D;
}
