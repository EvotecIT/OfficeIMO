using OfficeIMO.Email;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Reader.Email;

internal static class EmailStoreReaderAdapter {
    /// <summary>The store's limits and selected item parts, as options for a message read from inside an item.</summary>
    internal static EmailLoadOptions CreateMessageOptions(ReaderEmailStoreOptions options, EmailStoreReaderOptions effective) {
        EmailStoreItemReadOptions item = EmailStoreReaderProjection.GetItemReadOptions(options);
        EmailLoadOptions message = EmailStoreMessageReader.CreateOptions(effective,
            item.Includes(EmailStoreItemReadParts.AttachmentContent) ? null : false,
            item.MaxDecodedPropertyBytes, item.Includes(EmailStoreItemReadParts.EmbeddedItems));
        if (item.PreferStreamingAttachmentContent) message.ContentStorage = EmailReadContentStorage.TemporaryFiles;
        return message;
    }

    internal static IEnumerable<ReaderChunk> Read(
        string path,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(adapterOptions, readerOptions);
        using (EmailStore session = EmailStore.Open(path, effective, cancellationToken)) {
            EmailStoreProjection projection = EmailStoreReaderProjection.Create(
                session, path, adapterOptions, cancellationToken);
            return EmailReaderProjection.ProjectEmailDocumentsToChunks(
                projection.Documents,
                projection.LogicalPaths,
                projection.Diagnostics,
                projection.EmailFormat,
                path,
                readerOptions,
                cancellationToken, messageOptions: CreateMessageOptions(adapterOptions, effective), concealedTextPolicy: adapterOptions.ConcealedTextPolicy, parts: EmailStoreReaderProjection.GetItemReadOptions(adapterOptions).Parts);
        }
    }

    internal static IEnumerable<ReaderChunk> Read(
        Stream stream,
        string? sourceName,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(adapterOptions, readerOptions);
        string logicalSourceName = NormalizeSourceName(sourceName);
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream, effective.MaxInputBytes, out bool ownsParseStream, cancellationToken);
        try {
            using (EmailStore session = EmailStore.Open(
                parseStream, logicalSourceName, effective, leaveOpen: true, cancellationToken)) {
                EmailStoreProjection projection = EmailStoreReaderProjection.Create(
                    session, logicalSourceName, adapterOptions, cancellationToken);
                return EmailReaderProjection.ProjectEmailDocumentsToChunks(
                    projection.Documents,
                    projection.LogicalPaths,
                    projection.Diagnostics,
                    projection.EmailFormat,
                    logicalSourceName,
                    readerOptions,
                    cancellationToken, messageOptions: CreateMessageOptions(adapterOptions, effective), concealedTextPolicy: adapterOptions.ConcealedTextPolicy, parts: EmailStoreReaderProjection.GetItemReadOptions(adapterOptions).Parts).ToArray();
            }
        } finally {
            if (ownsParseStream) parseStream.Dispose();
        }
    }

    internal static OfficeDocumentReadResult ReadDocument(
        string path,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(adapterOptions, readerOptions);
        using (EmailStore session = EmailStore.Open(path, effective, cancellationToken)) {
            bool isDbx = session.Format == EmailStoreFormat.Dbx;
            // A DBX catalog projects sibling files. Hash the store source that supplies the content.
            string? dbxSourceHash = isDbx && adapterOptions.ComputeSourceHash
                ? session.GetDurableSourceFingerprint(cancellationToken)
                : null;
            EmailStoreProjection projection = EmailStoreReaderProjection.Create(
                session, path, adapterOptions, cancellationToken);
            OfficeDocumentReadResult result = EmailReaderProjection.ProjectEmailDocumentsToPathResult(
                projection.Documents,
                projection.LogicalPaths,
                projection.Diagnostics,
                projection.EmailFormat,
                path,
                path,
                readerOptions,
                cancellationToken,
                computeSourceHash: adapterOptions.ComputeSourceHash && !isDbx,
                messageOptions: CreateMessageOptions(adapterOptions, effective),
                concealedTextPolicy: adapterOptions.ConcealedTextPolicy, parts: EmailStoreReaderProjection.GetItemReadOptions(adapterOptions).Parts,
                capturedSourceHash: dbxSourceHash,
                capturedSourceLength: isDbx ? session.SourceLength : null);
            if (dbxSourceHash != null && !string.Equals(dbxSourceHash,
                session.GetDurableSourceFingerprint(cancellationToken), StringComparison.Ordinal)) {
                throw new InvalidDataException("The DBX source changed during Reader projection. Reopen the source and retry.");
            }
            return EmailStoreReaderProjection.EnrichResult(result, projection);
        }
    }

    internal static OfficeDocumentReadResult ReadDocument(
        Stream stream,
        string? sourceName,
        ReaderOptions readerOptions,
        ReaderEmailStoreOptions adapterOptions,
        CancellationToken cancellationToken) {
        EmailStoreReaderOptions effective = ReaderEmailStoreOptionsCloner.CreateEffective(adapterOptions, readerOptions);
        string logicalSourceName = NormalizeSourceName(sourceName);
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream, effective.MaxInputBytes, out bool ownsParseStream, cancellationToken);
        try {
            using (EmailStore session = EmailStore.Open(
                parseStream, logicalSourceName, effective, leaveOpen: true, cancellationToken)) {
                EmailStoreProjection projection = EmailStoreReaderProjection.Create(
                    session, logicalSourceName, adapterOptions, cancellationToken);
                OfficeDocumentReadResult result = EmailReaderProjection.ProjectEmailDocumentsToStreamResult(
                    projection.Documents,
                    projection.LogicalPaths,
                    projection.Diagnostics,
                    projection.EmailFormat,
                    logicalSourceName,
                    parseStream,
                    readerOptions,
                    cancellationToken,
                    computeSourceHash: adapterOptions.ComputeSourceHash, messageOptions: CreateMessageOptions(adapterOptions, effective), concealedTextPolicy: adapterOptions.ConcealedTextPolicy, parts: EmailStoreReaderProjection.GetItemReadOptions(adapterOptions).Parts);
                return EmailStoreReaderProjection.EnrichResult(result, projection);
            }
        } finally {
            if (ownsParseStream) parseStream.Dispose();
        }
    }

    private static string NormalizeSourceName(string? sourceName) {
        return string.IsNullOrWhiteSpace(sourceName) ? "email-store.bin" : sourceName!.Trim();
    }
}
