#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.
namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentStamper {
    /// <summary>
    /// Stamps arbitrary visual <see cref="PdfPageCanvas"/> content onto selected existing pages.
    /// Annotations, form fields, interactive metadata, outlines, and tagged structure remain separate editor concerns
    /// and are rejected by this visual-only operation.
    /// </summary>
    public void Content(
        Action<PdfPageCanvas, PdfStampPageContext> build,
        PdfCanvasStampOptions? options = null,
        System.Threading.CancellationToken cancellationToken = default) =>
        _document.Adopt(ContentCore(build, options, null, cancellationToken));

    private PdfDocument ContentCore(
        Action<PdfPageCanvas, PdfStampPageContext> build,
        PdfCanvasStampOptions? options,
        PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(build, nameof(build));
        return _document.ApplyMutation(input => PdfStamper.StampCanvas(input, build, options, readOptions ?? _document.ReadOptions), readOptions, cancellationToken: options?.CancellationToken ?? default);
    }

    /// <summary>Stamps the same arbitrary visual canvas content onto selected existing pages.</summary>
    public void Content(
        Action<PdfPageCanvas> build,
        PdfCanvasStampOptions? options = null,
        System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(build, nameof(build));
        Content((canvas, _) => build(canvas), options, cancellationToken);
    }

    /// <summary>Attempts to stamp arbitrary visual canvas content and returns diagnostics when blocked or failed.</summary>
    internal PdfOperationResult<PdfDocument> ContentResult(
        Action<PdfPageCanvas, PdfStampPageContext> build,
        PdfCanvasStampOptions? stampOptions = null,
        PdfLoadOptions? options = null) {
        Guard.NotNull(build, nameof(build));
        return _document.TryMutationOperation(
            "Stamp visual canvas content",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.ModifyPageContent,
            _ => ContentCore(build, stampOptions, options),
            options: options,
            cancellationToken: stampOptions?.CancellationToken ?? default);
    }
}
