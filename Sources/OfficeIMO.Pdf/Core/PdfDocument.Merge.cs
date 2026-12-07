namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
#pragma warning disable RS0026 // One document or a sequence, each with optional policy and cancellation.
    /// <summary>
    /// Creates a new PDF with this document followed by <paramref name="document"/>. Neither input changes.
    /// </summary>
    /// <param name="document">The document whose pages follow this document's pages.</param>
    /// <param name="options">
    /// An explicit structure policy for outlines, forms and tagged structure. Without one, the merge keeps this
    /// document's read options and structure the way the other <c>Append</c> overloads do.
    /// </param>
    /// <param name="cancellationToken">Cancels rewriting and the structure readback.</param>
    public PdfDocument Append(PdfDocument document, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        if (options is null) {
            cancellationToken.ThrowIfCancellationRequested();
            return MergeWith(document, ReadOptions, cancellationToken);
        }
        return MergeResult(options, new[] { this, document }, cancellationToken).RequireValue();
    }

    /// <summary>
    /// Creates a new PDF with this document followed by <paramref name="documents"/>, in order. None of the inputs change.
    /// </summary>
    /// <param name="documents">The documents whose pages follow this document's pages. An empty sequence copies this document.</param>
    /// <param name="options">The structure policy; <c>null</c> uses a default <see cref="PdfMergeOptions"/>.</param>
    /// <param name="cancellationToken">Cancels input enumeration, rewriting and the structure readback.</param>
    public PdfDocument Append(IEnumerable<PdfDocument> documents, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) =>
        AppendResult(documents, options, cancellationToken).RequireValue();

    /// <summary>
    /// Merges this document followed by <paramref name="documents"/> and returns the merged document together with the
    /// structure decisions and readback evidence in <see cref="PdfMergeResult.Report"/>.
    /// </summary>
    /// <param name="documents">The documents whose pages follow this document's pages. An empty sequence copies this document.</param>
    /// <param name="options">The structure policy; <c>null</c> uses a default <see cref="PdfMergeOptions"/>.</param>
    /// <param name="cancellationToken">Cancels input enumeration, rewriting and the structure readback.</param>
    public PdfMergeResult AppendResult(IEnumerable<PdfDocument> documents, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(documents, nameof(documents));
        return MergeResult(options ?? new PdfMergeOptions(), Prepend(this, documents), cancellationToken);
    }
#pragma warning restore RS0026

    private static IEnumerable<PdfDocument> Prepend(PdfDocument first, IEnumerable<PdfDocument> rest) {
        yield return first;
        foreach (PdfDocument document in rest) yield return document;
    }

    /// <summary>Merges loaded or generated documents using an explicit structure policy.</summary>
    internal static PdfDocument Merge(PdfMergeOptions options, params PdfDocument[] documents) =>
        Merge(options, (IEnumerable<PdfDocument>)documents);

    /// <summary>Merges loaded or generated documents using an explicit structure policy.</summary>
    internal static PdfDocument Merge(PdfMergeOptions options, IEnumerable<PdfDocument> documents) =>
        MergeResult(options, documents).RequireValue();

    /// <summary>Merges documents using an explicit structure policy with cancellation through readback.</summary>
    internal static PdfDocument Merge(PdfMergeOptions options, IEnumerable<PdfDocument> documents, CancellationToken cancellationToken) =>
        MergeResult(options, documents, cancellationToken).RequireValue();

    /// <summary>
    /// Merges caller-owned PDF byte payloads using an explicit structure policy.
    /// The inputs are consumed synchronously and are not retained by the returned document.
    /// </summary>
    internal static PdfDocument MergeBytes(PdfMergeOptions options, IEnumerable<byte[]> pdfs) =>
        MergeBytesResult(options, pdfs).RequireValue();

    /// <summary>Merges caller-owned PDF payloads using an explicit structure policy with cooperative cancellation.</summary>
    internal static PdfDocument MergeBytes(PdfMergeOptions options, IEnumerable<byte[]> pdfs, CancellationToken cancellationToken) =>
        MergeBytesResult(options, pdfs, cancellationToken).RequireValue();

    /// <summary>
    /// Merges caller-owned PDF byte payloads using an explicit structure policy and returns the merged artifact directly.
    /// The inputs are consumed synchronously and are not retained; the returned array is owned by the caller.
    /// </summary>
    internal static byte[] MergeToBytes(PdfMergeOptions options, params byte[][] pdfs) =>
        MergeToBytes(options, (IEnumerable<byte[]>)pdfs);

    /// <summary>
    /// Merges caller-owned PDF byte payloads using an explicit structure policy and returns the merged artifact directly.
    /// The inputs are consumed synchronously and are not retained; the returned array is owned by the caller.
    /// </summary>
    internal static byte[] MergeToBytes(PdfMergeOptions options, IEnumerable<byte[]> pdfs) =>
        MergeBytesResult(options, pdfs).OwnedBytes;

    /// <summary>Merges caller-owned payloads with an explicit structure policy and cancellation, returning caller-owned bytes.</summary>
    internal static byte[] MergeToBytes(PdfMergeOptions options, IEnumerable<byte[]> pdfs, CancellationToken cancellationToken) =>
        MergeBytesResult(options, pdfs, cancellationToken).OwnedBytes;

    /// <summary>Merges loaded or generated documents with an explicit structure policy and returns readback evidence.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, params PdfDocument[] documents) =>
        MergeResult(options, (IEnumerable<PdfDocument>)documents);

    /// <summary>Merges loaded or generated documents with an explicit structure policy and returns readback evidence.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, IEnumerable<PdfDocument> documents) =>
        MergeResult(options, documents, CancellationToken.None);

    /// <summary>Merges documents with an explicit structure policy and cooperative cancellation, returning readback evidence.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, IEnumerable<PdfDocument> documents, CancellationToken cancellationToken) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(documents, nameof(documents));
        cancellationToken.ThrowIfCancellationRequested();
        var retained = new List<PdfDocument>();
        foreach (PdfDocument document in documents) { cancellationToken.ThrowIfCancellationRequested(); retained.Add(document); }
        PdfDocument[] sources = retained.ToArray();
        if (sources.Length == 0) {
            throw new ArgumentException("At least one PDF document must be supplied.", nameof(documents));
        }

        if (sources.Any(static document => document is null)) {
            throw new ArgumentException("PDF documents cannot contain null entries.", nameof(documents));
        }

        byte[][] bytes = sources.Select(document => document.GetBytesForOperation(cancellationToken)).ToArray();
        PdfLoadOptions[] readOptions = sources.Select(static document => document.ReadOptions).ToArray();
        // Loaded sources already own a canonical parse; merging reuses it instead of parsing the bytes again.
        Func<PdfReadDocument>?[] readDocuments = sources.Select(document => document.GetOpenedReadDocumentFactory(cancellationToken)).ToArray();
        return PdfMerger.MergeResult(options, bytes, readOptions, readDocuments, cancellationToken);
    }

    /// <summary>
    /// Merges caller-owned PDF byte payloads with an explicit structure policy and returns readback evidence.
    /// The inputs are consumed synchronously and are not retained by the result.
    /// </summary>
    internal static PdfMergeResult MergeBytesResult(PdfMergeOptions options, IEnumerable<byte[]> pdfs) =>
        MergeBytesResult(options, pdfs, CancellationToken.None);

    /// <summary>Merges caller-owned payloads with cancellation through input enumeration, rewriting and readback.</summary>
    internal static PdfMergeResult MergeBytesResult(PdfMergeOptions options, IEnumerable<byte[]> pdfs, CancellationToken cancellationToken) {
        Guard.NotNull(options, nameof(options));
        List<byte[]> sources = CollectMergeByteSources(pdfs, cancellationToken);
        var readOptions = new PdfLoadOptions[sources.Count];
        for (int index = 0; index < readOptions.Length; index++) {
            readOptions[index] = PdfLoadOptions.Default;
        }
        return PdfMerger.MergeResult(options, sources, readOptions, cancellationToken);
    }

    /// <summary>Merges this PDF with another loaded or generated PDF and returns structure and readback evidence.</summary>
    internal PdfMergeResult MergeWithResult(PdfDocument document, PdfMergeOptions options) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        return MergeResult(options, this, document);
    }

    /// <summary>Merges this PDF with another document with cancellation through rewriting and structure readback.</summary>
    internal PdfMergeResult MergeWithResult(PdfDocument document, PdfMergeOptions options, CancellationToken cancellationToken) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        return MergeResult(options, new[] { this, document }, cancellationToken);
    }
}
