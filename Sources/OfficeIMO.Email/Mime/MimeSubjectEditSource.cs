using System.Security.Cryptography;

namespace OfficeIMO.Email;

/// <summary>Source ranges and baselines for a header-only rewrite without another copy of the message.</summary>
internal sealed class MimeSubjectEditSource {
    private readonly string? _originalSubject;
    private readonly int _subjectStart;
    private readonly int _subjectEnd;
    private readonly bool _requiresIncludingBcc;
    private readonly byte[] _modelFingerprint;
    private readonly byte[] _sourceFingerprint;

    private MimeSubjectEditSource(string? originalSubject, int subjectStart, int subjectEnd, bool requiresIncludingBcc,
        byte[] modelFingerprint, byte[] sourceFingerprint) {
        _originalSubject = originalSubject;
        _subjectStart = subjectStart;
        _subjectEnd = subjectEnd;
        _requiresIncludingBcc = requiresIncludingBcc;
        _modelFingerprint = modelFingerprint;
        _sourceFingerprint = sourceFingerprint;
    }

    internal static MimeSubjectEditSource? TryCapture(EmailDocument document, byte[] source) {
        if (document.Protection.IsProtected || document.Headers.Any(header =>
                EmailTransportIntegrity.IsSignatureChain(header.Name) || EmailTransportIntegrity.IsPayloadDependent(header.Name)))
            return null;
        if (!TryFindSubjectRange(source, document.HeaderList, out int start, out int end)) return null;
        byte[]? modelFingerprint = EmailDocumentStateFingerprint.TryCompute(document, ignoreRootSubject: true);
        if (modelFingerprint == null) return null;
        return new MimeSubjectEditSource(document.Subject, start, end, RequiresIncludingBcc(document, EmailLoadOptions.Defaults.MaxNestedMessageDepth),
            modelFingerprint, ComputeHash(source));
    }

    internal static MimeSubjectEditSource? FindEligible(EmailDocument document, EmailFileFormat format, EmailSaveOptions options) {
        MimeSubjectEditSource? baseline = document.MimeSubjectEditSource;
        byte[]? source = document.RawSource;
        if (format != EmailFileFormat.Eml || document.Format != EmailFileFormat.Eml || !options.PreserveRawSource || options.IgnoresSource ||
            baseline == null || source == null || baseline._requiresIncludingBcc && !options.IncludeBccHeader ||
            string.Equals(document.Subject, baseline._originalSubject, StringComparison.Ordinal) ||
            !EmailDocumentStateFingerprint.Matches(document, baseline._modelFingerprint, ignoreRootSubject: true) ||
            !ComputeHash(source).SequenceEqual(baseline._sourceFingerprint)) return null;

        return baseline;
    }

    internal MimeSubjectEdit CreateEdit(EmailDocument document) => new MimeSubjectEdit(document.RawSource!,
        _subjectStart, _subjectEnd, MimeWriter.SerializeSubjectHeader(document.Subject));

    internal static bool RequiresIncludingBcc(EmailDocument document, int maxDepth) =>
        HasBcc(document) || EmbeddedMessagesMayHoldBcc(document, maxDepth);

    /// <summary>Looks at the messages in the message without recursion. Nesting beyond the limit is not searched and counts as a yes.</summary>
    internal static bool EmbeddedMessagesMayHoldBcc(EmailDocument root, int maxDepth) {
        var visited = new HashSet<EmailDocument> { root };
        var pending = new Stack<(EmailDocument Document, int Depth)>();
        pending.Push((root, 0));
        while (pending.Count > 0) {
            (EmailDocument document, int depth) = pending.Pop();
            foreach (EmailAttachment attachment in document.Attachments) {
                if (attachment.EmbeddedDocument is { } embedded) {
                    if (depth >= maxDepth || HasBcc(embedded)) return true;
                    if (visited.Add(embedded)) pending.Push((embedded, depth + 1));
                } else if (attachment.MapiAttachMethod == 5) {
                    // The caller's read options or parser limits kept the embedded message opaque.
                    return true;
                }
            }
        }
        return false;
    }

    private static bool HasBcc(EmailDocument document) =>
        document.Headers.Any(static header => string.Equals(header.Name, "Bcc", StringComparison.OrdinalIgnoreCase));

    private static byte[] ComputeHash(byte[] source) {
        using SHA256 hash = SHA256.Create();
        return hash.ComputeHash(source);
    }

    // Only well-formed CRLF fields are edited. The parsed field count and order must agree with the source ranges.
    private static bool TryFindSubjectRange(byte[] source, IList<EmailHeader> headers, out int start, out int end) {
        int first = source.Length >= 3 && source[0] == 0xef && source[1] == 0xbb && source[2] == 0xbf ? 3 : 0;
        start = end = first;
        int fieldIndex = 0;
        bool subjectFound = false;
        bool inSubject = false;
        for (int line = first; line < source.Length;) {
            int newline = Array.IndexOf(source, (byte)'\n', line);
            if (newline <= line || source[newline - 1] != '\r' ||
                Array.IndexOf(source, (byte)'\r', line, newline - line - 1) >= 0) return false;
            if (newline == line + 1) return fieldIndex == headers.Count;

            if (source[line] == ' ' || source[line] == '\t') {
                if (fieldIndex == 0) return false;
            } else {
                int colon = Array.IndexOf(source, (byte)':', line, newline - line - 1);
                if (colon <= line || fieldIndex >= headers.Count || !string.Equals(
                        headers[fieldIndex++].Name, Encoding.ASCII.GetString(source, line, colon - line), StringComparison.Ordinal))
                    return false;
                inSubject = colon - line == "Subject".Length &&
                    string.Equals(headers[fieldIndex - 1].Name, "Subject", StringComparison.OrdinalIgnoreCase);
                if (inSubject) {
                    if (subjectFound) return false;
                    subjectFound = true;
                    start = line;
                }
            }
            line = newline + 1;
            if (inSubject) end = line;
        }
        return false;
    }
}

/// <summary>An EML write that replaces one header while copying the remaining source byte ranges.</summary>
internal sealed class MimeSubjectEdit {
    private readonly byte[] _source;
    private readonly int _subjectStart;
    private readonly int _subjectEnd;
    private readonly byte[] _subject;

    internal MimeSubjectEdit(byte[] source, int subjectStart, int subjectEnd, byte[] subject) {
        _source = source;
        _subjectStart = subjectStart;
        _subjectEnd = subjectEnd;
        _subject = subject;
    }

    internal long Length => _source.LongLength - (_subjectEnd - _subjectStart) + _subject.LongLength;

    internal void WriteTo(Stream output) {
        WriteRange(output, _source, 0, _subjectStart);
        WriteRange(output, _subject, 0, _subject.Length);
        WriteRange(output, _source, _subjectEnd, _source.Length);
    }

    private static void WriteRange(Stream output, byte[] bytes, int start, int end) {
        const int BufferSize = 64 * 1024;
        for (int offset = start; offset < end;) {
            int count = Math.Min(BufferSize, end - offset);
            output.Write(bytes, offset, count);
            offset += count;
        }
    }
}
