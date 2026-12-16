namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
#pragma warning disable RS0026 // One overload per source type, each with optional policy and cancellation.
    /// <summary>Appends the pages of <paramref name="document"/> to the end of this document. The appended document does not change.</summary>
    /// <param name="document">The document whose pages follow this document's pages.</param>
    /// <param name="options">
    /// An explicit structure policy for outlines, forms and tagged structure, and the callback that receives the merge
    /// report. Without one, the merge keeps this document's read options and structure.
    /// </param>
    /// <param name="cancellationToken">Cancels rewriting and the structure readback before this document changes.</param>
    public void Append(PdfDocument document, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        if (options is null) {
            cancellationToken.ThrowIfCancellationRequested();
            using PdfDocument merged = MergeWith(document, ReadOptions, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            Adopt(merged);
            return;
        }
        AdoptMerge(MergeResult(options, new[] { this, document }, cancellationToken), options, cancellationToken);
    }

    /// <summary>Appends the pages of <paramref name="documents"/>, in order, to the end of this document. The appended documents do not change.</summary>
    /// <param name="documents">The documents whose pages follow this document's pages. An empty sequence leaves the pages unchanged.</param>
    /// <param name="options">The structure policy and report callback; <c>null</c> uses a default <see cref="PdfMergeOptions"/>.</param>
    /// <param name="cancellationToken">Cancels input enumeration, rewriting and the structure readback before this document changes.</param>
    public void Append(IEnumerable<PdfDocument> documents, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(documents, nameof(documents));
        cancellationToken.ThrowIfCancellationRequested();
        using IEnumerator<PdfDocument> remaining = documents.GetEnumerator();
        if (!remaining.MoveNext()) {
            cancellationToken.ThrowIfCancellationRequested();
            return;
        }

        options ??= new PdfMergeOptions();
        AdoptMerge(MergeResult(options, Prepend(this, remaining), cancellationToken), options, cancellationToken);
    }

    /// <summary>Appends the pages of a PDF held in memory to the end of this document.</summary>
    /// <param name="pdf">The complete PDF file. It is read during this call and not retained.</param>
    /// <param name="options">The structure policy and report callback, or null to keep this document's structure.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    public void Append(ReadOnlyMemory<byte> pdf, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        if (pdf.IsEmpty) throw new ArgumentException("PDF bytes cannot be empty.", nameof(pdf));
        AppendBytes(PdfDocumentSource.GetWholeArrayOrCopy(pdf), options, cancellationToken);
    }

    /// <summary>Appends the pages of a PDF file to the end of this document.</summary>
    /// <param name="path">The PDF file to append.</param>
    /// <param name="options">The structure policy and report callback, or null to keep this document's structure.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    public void Append(string path, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        AppendBytes(PdfDocumentSource.FromPath(path, options: null, cancellationToken).Bytes, options, cancellationToken);
    }

    /// <summary>Appends the pages of a readable PDF stream, from its current position, to the end of this document.</summary>
    /// <param name="stream">The PDF stream. It is read during this call and stays open.</param>
    /// <param name="options">The structure policy and report callback, or null to keep this document's structure.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    public void Append(Stream stream, PdfMergeOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        AppendBytes(PdfDocumentSource.FromRemainingStream(stream, options: null, cancellationToken).Bytes, options, cancellationToken);
    }
#pragma warning restore RS0026

    private void AppendBytes(byte[] pdf, PdfMergeOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options is null) {
            using PdfDocument merged = MergeWith(pdf, ReadOptions, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            Adopt(merged);
            return;
        }

        using PdfDocument appended = PdfDocument.LoadOwned(pdf, null, cancellationToken);
        AdoptMerge(MergeResult(options, new[] { this, appended }, cancellationToken), options, cancellationToken);
    }

    private void AdoptMerge(PdfMergeResult result, PdfMergeOptions options, CancellationToken cancellationToken) {
        using PdfDocument merged = result.RequireValue();
        cancellationToken.ThrowIfCancellationRequested();
        options.OnReport?.Invoke(result.Report);
        cancellationToken.ThrowIfCancellationRequested();
        Adopt(merged);
    }

    private static IEnumerable<PdfDocument> Prepend(PdfDocument first, IEnumerator<PdfDocument> rest) {
        yield return first;
        do {
            yield return rest.Current;
        } while (rest.MoveNext());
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
