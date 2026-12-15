#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.
namespace OfficeIMO.Pdf;

/// <summary>
/// Stamping and watermarking operations for a <see cref="PdfDocument"/>. Each stamp changes the document in place.
/// </summary>
public sealed partial class PdfDocumentStamper {
    private readonly PdfDocument _document;

    internal PdfDocumentStamper(PdfDocument document) {
        _document = document;
    }

    /// <summary>
    /// Stamps text above existing content unless the options request otherwise.
    /// </summary>
    public void Text(string text, PdfTextStampOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(TextCore(text, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Creates a new PDF with text stamped above existing content using explicit target read options.</summary>
    private PdfDocument TextCore(string text, PdfTextStampOptions? options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.ApplyMutation(input => PdfStamper.StampText(input, text, options, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: options?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to create a new PDF with text stamped above existing content, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> TextResult(string text, PdfTextStampOptions? stampOptions = null, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Stamp text", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => TextCore(text, stampOptions, options), options: options, cancellationToken: stampOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Stamps an image above existing content unless the options request otherwise.
    /// </summary>
    public void Image(byte[] imageBytes, PdfImageStampOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(ImageCore(imageBytes, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Creates a new PDF with an image stamped above existing content using explicit target read options.</summary>
    private PdfDocument ImageCore(byte[] imageBytes, PdfImageStampOptions? options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(imageBytes, nameof(imageBytes));
        PdfImageInput.EnsureWithinLimit(imageBytes.LongLength, (options ?? new PdfImageStampOptions()).MaxEncodedImageBytes);
        return _document.ApplyMutation(input => PdfStamper.StampImage(input, imageBytes, options, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: options?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to create a new PDF with an image stamped above existing content, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> ImageResult(byte[] imageBytes, PdfImageStampOptions? stampOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(imageBytes, nameof(imageBytes));
        return _document.TryMutationOperation("Stamp image", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => ImageCore(imageBytes, stampOptions, options), options: options, cancellationToken: stampOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Stamps an image read from a readable image stream.
    /// </summary>
    public void Image(Stream imageStream, PdfImageStampOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(ImageCore(imageStream, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Creates a new PDF with an image stream stamped using explicit target read options.</summary>
    private PdfDocument ImageCore(Stream imageStream, PdfImageStampOptions? options, PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return ImageCore(PdfImageInput.ReadRemainingStream(imageStream, (options ?? new PdfImageStampOptions()).MaxEncodedImageBytes, options?.CancellationToken ?? default), options, readOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to create a new PDF with an image stamped from a readable image stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> ImageResult(Stream imageStream, PdfImageStampOptions? stampOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(imageStream, nameof(imageStream));
        return _document.TryMutationOperation("Stamp image", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => ImageCore(imageStream, stampOptions, options), options: options, cancellationToken: stampOptions?.CancellationToken ?? default);
    }

    /// <summary>Imports one page from another PDF above selected pages.</summary>
    public void OverlayPage(byte[] sourcePdf, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(OverlayPageCore(sourcePdf, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from another PDF above selected pages using explicit target read options.</summary>
    private PdfDocument OverlayPageCore(byte[] sourcePdf, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.ApplyMutation(input => PdfStamper.OverlayPage(input, sourcePdf, options, targetReadOptions ?? _document.ReadOptions), targetReadOptions, cancellationToken: options?.CancellationToken ?? default);
    }

    /// <summary>Imports one page from a readable PDF stream above selected pages.</summary>
    public void OverlayPage(Stream sourceStream, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(OverlayPageCore(sourceStream, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from a readable PDF stream using explicit target read options.</summary>
    private PdfDocument OverlayPageCore(Stream sourceStream, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return OverlayPageCore(PdfDocumentSource.FromRemainingStream(sourceStream, options?.SourceReadOptions, options?.CancellationToken ?? default).Bytes, options, targetReadOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Imports one page from a PDF file above selected pages.</summary>
    public void OverlayPage(string sourcePath, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(OverlayPageCore(sourcePath, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from a PDF file using explicit target read options.</summary>
    private PdfDocument OverlayPageCore(string sourcePath, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return OverlayPageCore(PdfDocumentSource.FromPath(sourcePath, options?.SourceReadOptions, options?.CancellationToken ?? default).Bytes, options, targetReadOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Attempts to import one page from another PDF above selected pages.</summary>
    internal PdfOperationResult<PdfDocument> OverlayPageResult(byte[] sourcePdf, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.TryMutationOperation("Overlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => OverlayPageCore(sourcePdf, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }

    /// <summary>Attempts to import one page from a readable PDF stream above selected pages.</summary>
    internal PdfOperationResult<PdfDocument> OverlayPageResult(Stream sourceStream, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return _document.TryMutationOperation("Overlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => OverlayPageCore(sourceStream, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }

    /// <summary>Attempts to import one page from a PDF file above selected pages.</summary>
    internal PdfOperationResult<PdfDocument> OverlayPageResult(string sourcePath, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return _document.TryMutationOperation("Overlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => OverlayPageCore(sourcePath, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }

    /// <summary>Imports one page from another PDF below selected pages.</summary>
    public void UnderlayPage(byte[] sourcePdf, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(UnderlayPageCore(sourcePdf, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from another PDF below selected pages using explicit target read options.</summary>
    private PdfDocument UnderlayPageCore(byte[] sourcePdf, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.ApplyMutation(input => PdfStamper.UnderlayPage(input, sourcePdf, options, targetReadOptions ?? _document.ReadOptions), targetReadOptions, cancellationToken: options?.CancellationToken ?? default);
    }

    /// <summary>Imports one page from a readable PDF stream below selected pages.</summary>
    public void UnderlayPage(Stream sourceStream, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(UnderlayPageCore(sourceStream, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from a readable PDF stream below selected pages using explicit target read options.</summary>
    private PdfDocument UnderlayPageCore(Stream sourceStream, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return UnderlayPageCore(PdfDocumentSource.FromRemainingStream(sourceStream, options?.SourceReadOptions, options?.CancellationToken ?? default).Bytes, options, targetReadOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Imports one page from a PDF file below selected pages.</summary>
    public void UnderlayPage(string sourcePath, PdfPageOverlayOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        _document.Adopt(UnderlayPageCore(sourcePath, options, _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>Imports one page from a PDF file below selected pages using explicit target read options.</summary>
    private PdfDocument UnderlayPageCore(string sourcePath, PdfPageOverlayOptions? options, PdfLoadOptions? targetReadOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return UnderlayPageCore(PdfDocumentSource.FromPath(sourcePath, options?.SourceReadOptions, options?.CancellationToken ?? default).Bytes, options, targetReadOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Attempts to import one page from another PDF below selected pages.</summary>
    internal PdfOperationResult<PdfDocument> UnderlayPageResult(byte[] sourcePdf, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.TryMutationOperation("Underlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => UnderlayPageCore(sourcePdf, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }

    /// <summary>Attempts to import one page from a readable PDF stream below selected pages.</summary>
    internal PdfOperationResult<PdfDocument> UnderlayPageResult(Stream sourceStream, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return _document.TryMutationOperation("Underlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => UnderlayPageCore(sourceStream, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }

    /// <summary>Attempts to import one page from a PDF file below selected pages.</summary>
    internal PdfOperationResult<PdfDocument> UnderlayPageResult(string sourcePath, PdfPageOverlayOptions? overlayOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return _document.TryMutationOperation("Underlay PDF page", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageContent, _ => UnderlayPageCore(sourcePath, overlayOptions, options), options: options, cancellationToken: overlayOptions?.CancellationToken ?? default);
    }
}
