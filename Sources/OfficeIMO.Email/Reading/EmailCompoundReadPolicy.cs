using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Maps bounded email-reader policy to the shared compound-file reader.</summary>
internal static class EmailCompoundReadPolicy {
    internal static OfficeCompoundReadOptions Create(EmailLoadOptions options) {
        var attachmentTotals = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        long totalAttachmentBytes = 0;
        long totalPropertyBytes = 0;
        return new OfficeCompoundReadOptions(
            options.MaxCompoundDirectoryEntries,
            options.MaxCompoundDirectoryEntries,
            options.MaxInputBytes,
            GetCompoundByteLimit(options, options.MaxDecodedPropertyBytes,
                options.MaxTotalAttachmentBytes),
            (path, size) => {
                string? attachmentPath = GetAttachmentPayloadPath(path);
                if (attachmentPath == null) {
                    totalPropertyBytes = checked(totalPropertyBytes + size);
                    if (totalPropertyBytes > options.MaxDecodedPropertyBytes) {
                        throw new OfficeCompoundStreamLimitExceededException(
                            nameof(EmailLoadOptions.MaxDecodedPropertyBytes), totalPropertyBytes,
                            options.MaxDecodedPropertyBytes);
                    }
                    return;
                }
                long attachmentBytes = checked((attachmentTotals.TryGetValue(attachmentPath, out long current)
                    ? current
                    : 0) + size);
                if (attachmentBytes > options.MaxAttachmentBytes) {
                    throw new OfficeCompoundStreamLimitExceededException(
                        nameof(EmailLoadOptions.MaxAttachmentBytes), attachmentBytes, options.MaxAttachmentBytes);
                }
                totalAttachmentBytes = checked(totalAttachmentBytes + size);
                if (totalAttachmentBytes > options.MaxTotalAttachmentBytes) {
                    throw new OfficeCompoundStreamLimitExceededException(
                        nameof(EmailLoadOptions.MaxTotalAttachmentBytes), totalAttachmentBytes,
                        options.MaxTotalAttachmentBytes);
                }
                attachmentTotals[attachmentPath] = attachmentBytes;
            }, preserveResourceLimits: true);
    }

    // An embedded object over the entry limit keeps its raw bytes and gets a diagnostic, so this policy does not report that
    // limit as a failure of the whole message.
    internal static OfficeCompoundReadOptions CreateForAttachment(EmailLoadOptions options,
        long existingTotalAttachmentBytes) {
        long attachmentBytes = 0;
        return new OfficeCompoundReadOptions(
            options.MaxCompoundDirectoryEntries,
            options.MaxCompoundDirectoryEntries,
            options.MaxInputBytes,
            GetCompoundByteLimit(options, 0,
                Math.Min(options.MaxAttachmentBytes,
                    Math.Max(0, options.MaxTotalAttachmentBytes - existingTotalAttachmentBytes))),
            (_, size) => {
                attachmentBytes = checked(attachmentBytes + size);
                if (attachmentBytes > options.MaxAttachmentBytes) {
                    throw new OfficeCompoundStreamLimitExceededException(
                        nameof(EmailLoadOptions.MaxAttachmentBytes), attachmentBytes,
                        options.MaxAttachmentBytes);
                }
                long total = checked(existingTotalAttachmentBytes + attachmentBytes);
                if (total > options.MaxTotalAttachmentBytes) {
                    throw new OfficeCompoundStreamLimitExceededException(
                        nameof(EmailLoadOptions.MaxTotalAttachmentBytes), total,
                        options.MaxTotalAttachmentBytes);
                }
            });
    }

    /// <summary>
    /// Names the option behind a container limit. Returns null when no option stopped the reader: the input is already within
    /// its byte limit, so a container whose streams add up to more declares damaged sizes.
    /// </summary>
    internal static OfficeLimitExceededException? CreateLimit(OfficeCompoundStreamLimitExceededException exception,
        EmailLoadOptions options) {
        // The total is lower than the input limit only when the decoded-content options made it so. It is checked against the
        // storage of small streams before any stream is known, and those hold message properties.
        if (exception.LimitName == nameof(OfficeCompoundReadOptions.MaxTotalStreamBytes) && exception.MaximumValue < options.MaxInputBytes)
            return EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxDecodedPropertyBytes), exception.ActualValue, options.MaxDecodedPropertyBytes);
        string? name = exception.LimitName switch {
            nameof(OfficeCompoundReadOptions.MaxDirectoryEntries) or nameof(OfficeCompoundReadOptions.MaxStreamCount)
                => nameof(EmailLoadOptions.MaxCompoundDirectoryEntries),
            nameof(EmailLoadOptions.MaxDecodedPropertyBytes) or nameof(EmailLoadOptions.MaxAttachmentBytes)
                or nameof(EmailLoadOptions.MaxTotalAttachmentBytes) => exception.LimitName,
            _ => null
        };
        return name == null ? null : EmailLimit.Exceeded(name, exception.ActualValue, exception.MaximumValue);
    }

    private static long GetCompoundByteLimit(EmailLoadOptions options, long propertyBytes,
        long attachmentBytes) {
        long paddingBytes = SaturatingMultiply(options.MaxCompoundDirectoryEntries, 63);
        long decodedBytes = SaturatingAdd(propertyBytes, attachmentBytes);
        return Math.Min(options.MaxInputBytes, SaturatingAdd(decodedBytes, paddingBytes));
    }

    private static long SaturatingAdd(long left, long right) {
        return left > long.MaxValue - right ? long.MaxValue : left + right;
    }

    private static long SaturatingMultiply(long left, long right) {
        return left > long.MaxValue / right ? long.MaxValue : left * right;
    }

    /// <summary>Whether a stream is the data of an attachment by value.</summary>
    internal static bool IsAttachmentContent(string path) {
        const string content = "/__substg1.0_37010102";
        if (path.Length == content.Length || !path.EndsWith(content, StringComparison.OrdinalIgnoreCase)) return false;
        int storage = path.LastIndexOf('/', path.Length - content.Length - 1) + 1;
        return path.IndexOf("__attach_version1.0_#", storage, StringComparison.OrdinalIgnoreCase) == storage;
    }

    private static string? GetAttachmentPayloadPath(string path) {
        const string attachmentPrefix = "__attach_version1.0_#";
        const string binaryPayload = "__substg1.0_37010102";
        const string objectPayload = "__substg1.0_3701000D/";
        int attachmentStart = path.IndexOf(attachmentPrefix, StringComparison.OrdinalIgnoreCase);
        if (attachmentStart < 0) return null;
        int attachmentEnd = path.IndexOf('/', attachmentStart);
        if (attachmentEnd < 0) return null;
        int relative = attachmentEnd + 1;
        bool isBinary = path.Length - relative == binaryPayload.Length &&
            string.Compare(path, relative, binaryPayload, 0, binaryPayload.Length, StringComparison.OrdinalIgnoreCase) == 0;
        if (!isBinary &&
            string.Compare(path, relative, objectPayload, 0, objectPayload.Length, StringComparison.OrdinalIgnoreCase) != 0) {
            return null;
        }
        return path.Substring(0, attachmentEnd);
    }
}
