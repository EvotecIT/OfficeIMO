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
        bool includeEmbeddedMessages = true, bool preferStreamingAttachmentContent = false) {
        try {
            var reader = new EmailDocumentReader(CreateOptions(options, includeAttachmentContent, maxDecodedPropertyBytes, includeEmbeddedMessages));
            return preferStreamingAttachmentContent || !(includeAttachmentContent ?? options.RetainAttachmentContent)
                ? reader.ReadDocument(stream, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, cancellationToken: cancellationToken)
                : reader.ReadDocument(stream, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw ConvertLimit(exception);
        }
    }

    internal static EmailLoadOptions CreateOptions(EmailStoreReaderOptions options,
        bool? includeAttachmentContent = null,
        long? maxDecodedPropertyBytes = null,
        bool includeEmbeddedMessages = true) =>
        new EmailLoadOptions {
            MaxInputBytes = options.MaxMessageBytes,
            MaxAttachmentBytes = options.MaxAttachmentBytes,
            MaxTotalAttachmentBytes = options.MaxTotalAttachmentBytes,
            MaxNestedMessageDepth = options.MaxNestedMessageDepth,
            IncludeAttachmentContent = includeAttachmentContent ?? options.RetainAttachmentContent,
            MaxMapiPropertyCount = options.MaxPropertiesPerItem,
            MaxDecodedPropertyBytes = Math.Min(maxDecodedPropertyBytes ?? options.MaxDecodedPropertyBytesPerItem, options.MaxDecodedPropertyBytesPerItem),
            MaxAttachmentCount = options.MaxAttachmentsPerItem,
            IncludeEmbeddedMessages = includeEmbeddedMessages
        };

    internal static OfficeLimitExceededException ConvertLimit(OfficeLimitExceededException exception) {
        string name = exception.LimitName == nameof(EmailLoadOptions.MaxInputBytes)
            ? nameof(EmailStoreReaderOptions.MaxMessageBytes)
            : exception.LimitName == nameof(EmailLoadOptions.MaxAttachmentBytes)
                ? nameof(EmailStoreReaderOptions.MaxAttachmentBytes)
                : exception.LimitName == nameof(EmailLoadOptions.MaxTotalAttachmentBytes)
                    ? nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes)
                    : exception.LimitName == nameof(EmailLoadOptions.MaxMapiPropertyCount)
                        ? nameof(EmailStoreReaderOptions.MaxPropertiesPerItem)
                        : exception.LimitName == nameof(EmailLoadOptions.MaxDecodedPropertyBytes)
                            ? nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytesPerItem)
                            : exception.LimitName == nameof(EmailLoadOptions.MaxAttachmentCount)
                                ? nameof(EmailStoreReaderOptions.MaxAttachmentsPerItem)
                            : exception.LimitName;
        return EmailStoreLimit.Exceeded(name, exception.Actual, exception.Limit);
    }
}
