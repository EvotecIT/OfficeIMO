using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Reads one Apple Mail EMLX envelope and delegates its RFC message to OfficeIMO.Email.</summary>
internal sealed class EmlxStoreReader {
    private const int MaxLengthPrefixBytes = 64;
    private const string FolderId = "emlx:folder:apple-mail";
    private readonly EmailStoreReaderOptions _options;
    private readonly bool? _includeAttachmentContent;
    private readonly bool _includeEmbeddedMessages;
    private readonly long _propertyLimit;
    private readonly EmailStoreReadResources? _resources;
    private readonly bool _preferStreaming;
    private readonly bool _keepsOriginal;
    private readonly Func<string, Stream?>? _partialPartOpener;
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();

    internal EmlxStoreReader(EmailStoreReaderOptions options, bool? includeAttachmentContent = null, long? maxDecodedPropertyBytes = null,
        bool includeEmbeddedMessages = true, EmailStoreReadResources? resources = null,
        bool preferStreamingAttachmentContent = false, Func<string, Stream?>? partialPartOpener = null,
        bool keepsOriginal = false) {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _includeAttachmentContent = includeAttachmentContent;
        _includeEmbeddedMessages = includeEmbeddedMessages && options.EmlxMessageOptions?.IncludeEmbeddedMessages != false;
        _resources = resources;
        _preferStreaming = preferStreamingAttachmentContent;
        _partialPartOpener = partialPartOpener;
        _keepsOriginal = keepsOriginal;
        _propertyLimit = Math.Min(options.MaxDecodedPropertyBytes, maxDecodedPropertyBytes ?? options.MaxDecodedPropertyBytes);
    }

    internal static bool HasEnvelopePrefix(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead || !stream.CanSeek) return false;
        long originalPosition = stream.Position;
        try {
            stream.Position = 0;
            long declaredMessageBytes = ReadLengthPrefix(stream, CancellationToken.None);
            return declaredMessageBytes <= stream.Length - stream.Position;
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException ||
                                             exception is NotSupportedException) {
            return false;
        } finally {
            stream.Position = originalPosition;
        }
    }

    /// <summary>Returns the stored message, or null for a partial file, whose attachments are stored elsewhere.</summary>
    internal static byte[]? ReadOriginalMessage(Stream stream, string? sourceName, EmailStoreReaderOptions options,
        CancellationToken cancellationToken) {
        if (IsPartial(GetItemName(sourceName))) return null;
        long length = OpenMessage(stream, options, cancellationToken);
        if (length > int.MaxValue) throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes), length, int.MaxValue);
        return ReadExact(stream, (int)length, cancellationToken, "The EMLX message ended unexpectedly.");
    }

    private static bool IsPartial(string itemName) => itemName.EndsWith(".partial.emlx", StringComparison.OrdinalIgnoreCase);

    /// <summary>Leaves the stream at the start of the message and returns its length.</summary>
    private static long OpenMessage(Stream stream, EmailStoreReaderOptions options, CancellationToken cancellationToken) {
        stream.Position = 0;
        long declaredMessageBytes = ReadLengthPrefix(stream, cancellationToken);
        if (declaredMessageBytes > options.MaxMessageBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes),
                declaredMessageBytes, options.MaxMessageBytes);
        }
        if (declaredMessageBytes > stream.Length - stream.Position) {
            throw new InvalidDataException("The EMLX message byte count exceeds the remaining source length.");
        }
        return declaredMessageBytes;
    }

    internal EmailStoreReadResult Read(Stream stream, string? sourceName, CancellationToken cancellationToken) {
        long declaredMessageBytes = OpenMessage(stream, _options, cancellationToken);
        long messageStart = stream.Position;
        string itemName = GetItemName(sourceName);
        bool isPartial = IsPartial(itemName);
        using var messageStream = new EmailStoreSegmentStream(stream, messageStart, declaredMessageBytes);
        using EmlxPartialMessageRecovery? recovery = isPartial
            ? EmlxPartialMessageRecovery.Restore(messageStream, _options, _propertyLimit, _partialPartOpener, _diagnostics, cancellationToken) : null;
        using var bufferedMessage = new BufferedStream(recovery?.Message ?? messageStream, 64 * 1024);
        using EmailReadResult emailResult = EmailStoreMessageReader.Read(bufferedMessage, _options, cancellationToken,
            _keepsOriginal && !isPartial, out byte[]? original, _includeAttachmentContent, _propertyLimit, _includeEmbeddedMessages, _preferStreaming);
        stream.Position = checked(messageStart + declaredMessageBytes);
        CopyDiagnostics(emailResult.Diagnostics);

        string itemId = string.Concat("emlx:item:", itemName);
        var store = new EmailStoreContents {
            Format = EmailStoreFormat.Emlx,
            DisplayName = GetDisplayName(itemName)
        };
        var folder = new EmailStoreFolder(FolderId, null, "Apple Mail");
        store.MutableFolders.Add(folder);

        EmailDocument document = emailResult.Document;
        document.Properties["EmailStore:Format"] = EmailStoreFormat.Emlx.ToString();
        document.Properties["EmailStore:ItemId"] = itemId;
        document.Properties["EmailStore:FolderId"] = FolderId;
        document.Properties["Emlx:SourceName"] = itemName;
        document.Properties["Emlx:DeclaredMessageBytes"] = declaredMessageBytes;
        document.Properties["Emlx:IsPartial"] = isPartial;
        if (recovery != null) {
            document.Properties["Emlx:RecoveredPartCount"] = recovery.RecoveredParts;
            document.Properties["Emlx:UnresolvedPartCount"] = recovery.UnresolvedParts;
        }

        long decodedPropertyBytes = emailResult.ProcessingBudget.DecodedPropertyBytes;
        decodedPropertyBytes = checked(decodedPropertyBytes + ReadMetadata(stream, document, itemName, decodedPropertyBytes, cancellationToken));
        if (isPartial) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_EMLX_PARTIAL_MESSAGE",
                "This partial EMLX includes locally identified content and any supported recovered siblings. Offline completeness cannot establish whether Apple Mail has further remote content.",
                OfficeDiagnosticSeverity.Warning,
                itemName));
        }

        EmailStoreItemReadParts loadedParts = EmailStoreItemReadParts.All;
        if (!(_includeAttachmentContent ?? _options.RetainAttachmentContent))
            loadedParts &= ~EmailStoreItemReadParts.AttachmentContent;
        if (!_includeEmbeddedMessages) loadedParts &= ~EmailStoreItemReadParts.EmbeddedItems;
        folder.MutableItems.Add(new EmailStoreItem(
            itemId, FolderId, document, loadedParts: loadedParts, format: EmailStoreFormat.Emlx) {
            DecodedPropertyBytes = decodedPropertyBytes, OriginalMessage = original });
        _resources?.Adopt(emailResult);
        return new EmailStoreReadResult(store, _diagnostics.AsReadOnly(), stream.Length);
    }

    private long ReadMetadata(Stream stream, EmailDocument document, string itemName, long previousDecodedBytes,
        CancellationToken cancellationToken) {
        long metadataLength = stream.Length - stream.Position;
        if (metadataLength == 0) return 0;
        if (metadataLength > _propertyLimit - previousDecodedBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                checked(metadataLength + previousDecodedBytes), _propertyLimit);
        }
        if (metadataLength > int.MaxValue) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                metadataLength, Math.Min(_propertyLimit, int.MaxValue));
        }

        byte[] metadata = ReadExact(stream, (int)metadataLength, cancellationToken,
            "The EMLX metadata trailer ended unexpectedly.");
        document.Properties["Emlx:RawMetadata"] = metadata;
        int contentOffset = FirstContentOffset(metadata);
        if (contentOffset == metadata.Length) return metadataLength;
        try {
            IReadOnlyDictionary<string, object?> values = EmlxPlistReader.Read(
                metadata, contentOffset, _options, cancellationToken,
                _propertyLimit - previousDecodedBytes - metadataLength, out long decodedBytes);
            ApplyMetadata(document, values);
            return checked(metadataLength + decodedBytes);
        } catch (NotSupportedException exception) {
            document.Properties["Emlx:MetadataOpaque"] = true;
            _diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EMLX_METADATA_UNSUPPORTED",
                exception.Message, OfficeDiagnosticSeverity.Warning, itemName));
        } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.EmailStore) {
            throw;
        } catch (Exception exception) when (exception is InvalidDataException || exception is FormatException ||
                                             exception is System.Xml.XmlException) {
            document.Properties["Emlx:MetadataOpaque"] = true;
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_EMLX_METADATA_INVALID",
                exception.Message,
                OfficeDiagnosticSeverity.Warning,
                itemName));
        }
        return metadataLength;
    }

    private static void ApplyMetadata(EmailDocument document, IReadOnlyDictionary<string, object?> values) {
        // Properties is case-insensitive; retain the exact plist dictionary as the authoritative key catalog.
        document.Properties["Emlx:Metadata"] = values;
        var keyCounts = values.Keys.GroupBy(key => key, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, object?> pair in values) {
            if (keyCounts[pair.Key] == 1) {
                document.Properties[string.Concat("Emlx:Metadata:", pair.Key)] = pair.Value;
            }
        }

        if (TryInt64(values, "flags", out long flags)) ApplyFlags(document, flags);
        if (TryInt64(values, "date-received", out long received)) {
            document.ReceivedDate = FromUnixSeconds(received);
        }
        if (!document.Date.HasValue && TryInt64(values, "date-sent", out long sent)) {
            document.Date = FromUnixSeconds(sent);
        }
        if (document.Subject == null && values.TryGetValue("subject", out object? subject) && subject is string text) {
            document.Subject = text;
        }
        if (document.MessageId == null && values.TryGetValue("message-id", out object? messageId) &&
            messageId is string identifier) document.MessageId = identifier;
    }

    private static void ApplyFlags(EmailDocument document, long flags) {
        document.MessageMetadata.IsRead = (flags & (1L << 0)) != 0;
        document.MessageMetadata.IsDraft = document.MessageMetadata.IsDraft || (flags & (1L << 6)) != 0;
        document.Properties["Emlx:Flag:Deleted"] = (flags & (1L << 1)) != 0;
        document.Properties["Emlx:Flag:Answered"] = (flags & (1L << 2)) != 0;
        document.Properties["Emlx:Flag:Encrypted"] = (flags & (1L << 3)) != 0;
        document.Properties["Emlx:Flag:Flagged"] = (flags & (1L << 4)) != 0;
        document.Properties["Emlx:Flag:Recent"] = (flags & (1L << 5)) != 0;
        document.Properties["Emlx:Flag:Initial"] = (flags & (1L << 7)) != 0;
        document.Properties["Emlx:Flag:Forwarded"] = (flags & (1L << 8)) != 0;
        document.Properties["Emlx:Flag:Redirected"] = (flags & (1L << 9)) != 0;
        document.Properties["Emlx:Flag:AttachmentCount"] = (int)((flags >> 10) & 0x3F);
        document.Properties["Emlx:Flag:PriorityLevel"] = (int)((flags >> 16) & 0x7F);
        document.Properties["Emlx:Flag:Signed"] = (flags & (1L << 23)) != 0;
        document.Properties["Emlx:Flag:IsJunk"] = (flags & (1L << 24)) != 0;
        document.Properties["Emlx:Flag:IsNotJunk"] = (flags & (1L << 25)) != 0;
    }

    private void CopyDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                diagnostic.Code,
                diagnostic.Message,
                diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                diagnostic.Location));
        }
    }

    private static long ReadLengthPrefix(Stream stream, CancellationToken cancellationToken) {
        var prefix = new byte[MaxLengthPrefixBytes];
        int count = 0;
        while (count < prefix.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int value = stream.ReadByte();
            if (value < 0) throw new InvalidDataException("The EMLX length prefix is missing its line terminator.");
            if (value == '\n') break;
            prefix[count++] = (byte)value;
        }
        if (count == prefix.Length) throw new InvalidDataException("The EMLX length prefix is too long.");

        int start = 0;
        int end = count;
        while (start < end && (prefix[start] == ' ' || prefix[start] == '\t')) start++;
        while (end > start && (prefix[end - 1] == ' ' || prefix[end - 1] == '\t' || prefix[end - 1] == '\r')) end--;
        if (start == end) throw new InvalidDataException("The EMLX length prefix is empty.");
        long result = 0;
        for (int index = start; index < end; index++) {
            byte value = prefix[index];
            if (value < '0' || value > '9') throw new InvalidDataException("The EMLX length prefix must contain decimal digits only.");
            int digit = value - '0';
            if (result > (long.MaxValue - digit) / 10) throw new InvalidDataException("The EMLX length prefix exceeds Int64.");
            result = result * 10 + digit;
        }
        return result;
    }

    private static byte[] ReadExact(Stream stream, int length, CancellationToken cancellationToken, string error) {
        var data = new byte[length];
        int offset = 0;
        while (offset < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(data, offset, data.Length - offset);
            if (read == 0) throw new InvalidDataException(error);
            offset += read;
        }
        return data;
    }

    private static int FirstContentOffset(byte[] data) {
        int offset = 0;
        while (offset < data.Length && (data[offset] == ' ' || data[offset] == '\t' ||
                                        data[offset] == '\r' || data[offset] == '\n')) offset++;
        return offset;
    }

    private static bool TryInt64(IReadOnlyDictionary<string, object?> values, string key, out long value) {
        if (values.TryGetValue(key, out object? item)) {
            if (item is long integer) { value = integer; return true; }
            if (item is int smallInteger) { value = smallInteger; return true; }
        }
        value = 0;
        return false;
    }

    private static DateTimeOffset? FromUnixSeconds(long seconds) {
        try {
            return new DateTimeOffset(1970, 1, 1, 0, 0, 0, TimeSpan.Zero).AddSeconds(seconds);
        } catch (ArgumentOutOfRangeException) {
            return null;
        }
    }

    private static string GetItemName(string? sourceName) {
        if (sourceName == null || sourceName.Trim().Length == 0) return "message.emlx";
        try {
            return Path.GetFileName(sourceName);
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException) {
            return sourceName ?? "message.emlx";
        }
    }

    private static string GetDisplayName(string itemName) {
        string name = itemName.EndsWith(".emlx", StringComparison.OrdinalIgnoreCase)
            ? itemName.Substring(0, itemName.Length - 5)
            : itemName;
        return name.EndsWith(".partial", StringComparison.OrdinalIgnoreCase)
            ? name.Substring(0, name.Length - 8)
            : name;
    }
}
