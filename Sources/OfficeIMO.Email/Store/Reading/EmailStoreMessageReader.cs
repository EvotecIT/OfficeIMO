using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal static class EmailStoreMessageReader {
    internal static EmailReadResult Read(byte[] bytes, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, bool? includeAttachmentContent = null, long? maxDecodedPropertyBytes = null,
        bool includeEmbeddedMessages = true) {
        try {
            return new EmailDocumentReader(CreateOptions(options, includeAttachmentContent, maxDecodedPropertyBytes, includeEmbeddedMessages))
                .ReadDocument(bytes, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw ConvertLimit(exception);
        }
    }

    internal static EmailReadResult Read(Stream stream, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, bool? includeAttachmentContent = null, long? maxDecodedPropertyBytes = null,
        bool includeEmbeddedMessages = true, bool preferStreamingAttachmentContent = false) =>
        Read(stream, options, cancellationToken, keepsOriginal: false, out _, includeAttachmentContent, maxDecodedPropertyBytes,
            includeEmbeddedMessages, preferStreamingAttachmentContent);

    /// <summary>Reads a message and, when asked and read into memory, returns the bytes it was read from.</summary>
    internal static EmailReadResult Read(Stream stream, EmailStoreReaderOptions options,
        CancellationToken cancellationToken, bool keepsOriginal, out byte[]? original, bool? includeAttachmentContent,
        long? maxDecodedPropertyBytes, bool includeEmbeddedMessages, bool preferStreamingAttachmentContent, string? sourceName = null) {
        original = null;
        try {
            var reader = new EmailDocumentReader(CreateOptions(options, includeAttachmentContent, maxDecodedPropertyBytes, includeEmbeddedMessages));
            if (preferStreamingAttachmentContent || !(includeAttachmentContent ?? options.RetainAttachmentContent))
                return reader.ReadDocument(stream, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, sourceName, cancellationToken);
            if (!keepsOriginal) return reader.ReadDocument(stream, sourceName, cancellationToken);
            original = EmailByteReader.ReadAll(stream, options.MaxMessageBytes, cancellationToken);
            return reader.ReadOwned(original, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw ConvertLimit(exception);
        }
    }

    internal static EmailLoadOptions CreateOptions(EmailStoreReaderOptions options,
        bool? includeAttachmentContent = null,
        long? maxDecodedPropertyBytes = null,
        bool includeEmbeddedMessages = true) {
        EmailLoadOptions message = options.EmlxMessageOptions?.Clone() ?? new EmailLoadOptions();
        // The raw Apple Mail source includes the envelope and property list, not just this MIME segment.
        if (message.ContentStorage == EmailReadContentStorage.Memory) message.PreserveRawSource = false;
        message.SourceStaysInStore = options.EmlxMessageOptions == null;
        message.MaxInputBytes = options.MaxMessageBytes;
        message.MaxAttachmentBytes = options.MaxAttachmentBytes;
        message.MaxTotalAttachmentBytes = options.MaxTotalAttachmentBytes;
        message.MaxNestedMessageDepth = options.MaxNestedMessageDepth;
        message.IncludeAttachmentContent &= includeAttachmentContent ?? options.RetainAttachmentContent;
        message.MaxMapiProperties = options.MaxPropertiesPerItem;
        message.MaxDecodedPropertyBytes = Math.Min(maxDecodedPropertyBytes ?? options.MaxDecodedPropertyBytes, options.MaxDecodedPropertyBytes);
        message.MaxAttachments = options.MaxAttachments;
        message.IncludeEmbeddedMessages &= includeEmbeddedMessages;
        return message;
    }

    internal static OfficeLimitExceededException ConvertLimit(OfficeLimitExceededException exception) {
        string name = exception.LimitName == nameof(EmailLoadOptions.MaxInputBytes)
            ? nameof(EmailStoreReaderOptions.MaxMessageBytes)
            : exception.LimitName == nameof(EmailLoadOptions.MaxAttachmentBytes)
                ? nameof(EmailStoreReaderOptions.MaxAttachmentBytes)
                : exception.LimitName == nameof(EmailLoadOptions.MaxTotalAttachmentBytes)
                    ? nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes)
                    : exception.LimitName == nameof(EmailLoadOptions.MaxMapiProperties)
                        ? nameof(EmailStoreReaderOptions.MaxPropertiesPerItem)
                        : exception.LimitName == nameof(EmailLoadOptions.MaxDecodedPropertyBytes)
                            ? nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)
                            : exception.LimitName == nameof(EmailLoadOptions.MaxAttachments)
                                ? nameof(EmailStoreReaderOptions.MaxAttachments)
                            : exception.LimitName;
        return EmailStoreLimit.Exceeded(name, exception.Actual, exception.Limit);
    }
}
