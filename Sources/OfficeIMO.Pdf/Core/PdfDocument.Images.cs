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
    public byte[] ToBytes() => (byte[])_bytes.Clone();

    /// <summary>Opens a read-only stream over the encoded image payload.</summary>
    public Stream OpenRead() => new MemoryStream(_bytes, writable: false);

    internal byte[] ToBytes(CancellationToken cancellationToken) {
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
    public static PdfImageDocumentSource FromFile(string path, long maxEncodedImageBytes) =>
        FromFile(path, maxEncodedImageBytes, CancellationToken.None);

    internal static PdfImageDocumentSource FromFile(string path, long maxEncodedImageBytes, CancellationToken cancellationToken) {
        byte[] bytes = PdfImageInput.ReadFile(path, maxEncodedImageBytes, cancellationToken);
        if (bytes.Length == 0) throw new ArgumentException("Image bytes cannot be empty.", nameof(path));
        PdfImageInput.ValidateRasterContent(bytes, Path.GetFileName(path), cancellationToken);
        return new PdfImageDocumentSource(bytes, Path.GetFileName(path), takeOwnership: true);
    }

    internal long EncodedByteLength => _bytes.LongLength;
}

public sealed partial class PdfDocument {
    /// <summary>Creates one PDF page per image file in caller order.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<string> imagePaths,
        ImagePdfExportOptions? options = null) {
        Guard.NotNull(imagePaths, nameof(imagePaths));
        ImagePdfExportOptions effective = ImagePdfExportOptions.CreateEffective(options);
        return CreateFromImagesCore(imagePaths.Select(path => PdfImageDocumentSource.FromFile(path, effective.MaxEncodedImageBytes)), effective, CancellationToken.None);
    }

    /// <summary>Creates one PDF page per image file in caller order with cooperative cancellation.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<string> imagePaths,
        ImagePdfExportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(imagePaths, nameof(imagePaths));
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions effective = ImagePdfExportOptions.CreateEffective(options);
        return CreateFromImagesCore(
            imagePaths.Select(path => PdfImageDocumentSource.FromFile(path, effective.MaxEncodedImageBytes, cancellationToken)),
            effective,
            cancellationToken);
    }

    /// <summary>Creates one PDF page per encoded image source in caller order.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<PdfImageDocumentSource> images,
        ImagePdfExportOptions? options = null) {
        return CreateFromImages(images, options, CancellationToken.None);
    }

    /// <summary>Creates one PDF page per encoded image source in caller order with cooperative cancellation.</summary>
    internal static PdfDocument CreateFromImages(
        IEnumerable<PdfImageDocumentSource> images,
        ImagePdfExportOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(images, nameof(images));
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions effective = ImagePdfExportOptions.CreateEffective(options);
        return CreateFromImagesCore(images, effective, cancellationToken);
    }

    private static PdfDocument CreateFromImagesCore(
        IEnumerable<PdfImageDocumentSource> images,
        ImagePdfExportOptions effective,
        CancellationToken cancellationToken) {
        var document = new PdfDocument(new PdfCreateOptions { MaxGeneratedOutputBytes = effective.MaxOutputBytes }, useThemeDefaults: false);
        int sourceCount = 0;
        foreach (PdfImageDocumentSource source in images) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source is null) throw new ArgumentException("Image sources cannot contain null entries.", nameof(images));
            PdfImageInput.EnsureWithinLimit(source.EncodedByteLength, effective.MaxEncodedImageBytes);
            byte[] sourceBytes = source.ToBytes(cancellationToken);
            PreparedImage prepared = PrepareImageBytes(sourceBytes,
                keepDeepSamples: document._options.FileVersion >= PdfFileVersion.Pdf15, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            OfficePageSize pageSize = ResolveImagePageSize(prepared.Info, effective);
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
                    altText: alternativeText)));
            sourceCount++;
        }
        if (sourceCount == 0) throw new ArgumentException("At least one image is required.", nameof(images));
        cancellationToken.ThrowIfCancellationRequested();
        return document;
    }

    internal static PreparedImage PrepareImageDocumentSource(
        byte[] sourceBytes,
        CancellationToken cancellationToken) => PrepareImageBytes(sourceBytes, cancellationToken);

    private static OfficePageSize ResolveImagePageSize(OfficeImageInfo info, ImagePdfExportOptions options) {
        double dpiX = ResolveImageDpi(info.DpiX);
        double dpiY = ResolveImageDpi(info.DpiY);
        bool isLandscape = info.Width > 0 && info.Height > 0 &&
            info.Width / dpiX > info.Height / dpiY;
        OfficePageSize pageSize;
        if (options.FixedPageSize.HasValue) {
            pageSize = options.FixedPageSize.Value;
        } else if (info.Width > 0 && info.Height > 0) {
            double width = info.Width * 72D / dpiX;
            double height = info.Height * 72D / dpiY;
            double maximumContentDimension = options.MaxPageDimension.ToPoints() - options.Margin.ToPoints() * 2D;
            if (maximumContentDimension <= 0D) {
                throw new ArgumentException("Page margins leave no printable image area.", nameof(options));
            }
            double scale = Math.Min(1D, maximumContentDimension / Math.Max(width, height));
            pageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(width * scale + options.Margin.ToPoints() * 2D),OfficeIMO.OfficeLength.Points(height * scale + options.Margin.ToPoints() * 2D));
            return pageSize;
        } else {
            pageSize = options.FallbackPageSize;
        }

        if (options.AutoOrientPage) pageSize = isLandscape ? pageSize.Landscape() : pageSize.Portrait();
        if (pageSize.Width.ToPoints() > options.MaxPageDimension.ToPoints() || pageSize.Height.ToPoints() > options.MaxPageDimension.ToPoints()) {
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
