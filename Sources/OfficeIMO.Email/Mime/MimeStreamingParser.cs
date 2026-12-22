using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>
/// Builds a metadata/body skeleton while decoding ordinary attachment entities directly to file-backed sources.
/// The established MIME parser then applies the complete semantic projection to the bounded skeleton.
/// </summary>
internal sealed class MimeStreamingParser {
    private readonly MimeReadCursor _input;
    private readonly EmailLoadOptions _options;
    private readonly IList<EmailDiagnostic> _diagnostics;
    private readonly CancellationToken _cancellationToken;
    private readonly EmailReadWorkspace? _workspace;
    private readonly List<MimeSourcePart>? _sourceParts;
    private readonly EmailProcessingBudget _budget;
    private readonly List<ExternalPart> _externalParts = new List<ExternalPart>();
    private int _analyzedPartCount;
    private int _analyzedAttachmentCount;
    private long _totalAttachmentBytes;
    private bool _hasTextBody;
    private bool _hasHtmlBody;
    private bool _hasRtfBody;

    private MimeStreamingParser(Stream input, EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics, CancellationToken cancellationToken, EmailReadWorkspace? workspace,
        EmailProcessingBudget budget, List<MimeSourcePart>? sourceParts = null) {
        _input = new MimeReadCursor(input);
        _options = options;
        _diagnostics = diagnostics;
        _cancellationToken = cancellationToken;
        _workspace = workspace;
        _budget = budget;
        _sourceParts = sourceParts;
    }

    /// <summary>Inspects bounded MIME ranges without decoding or retaining attachment payloads.</summary>
    internal static IReadOnlyList<MimeSourcePart> InspectParts(Stream input, EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics, CancellationToken cancellationToken) {
        var parts = new List<MimeSourcePart>();
        var parser = new MimeStreamingParser(input, options, diagnostics, cancellationToken, null,
            new EmailProcessingBudget(options), parts);
        parser.AnalyzeMessage(input.Position, input.Length, 0, "message");
        return parts;
    }

    internal static EmailDocument Parse(Stream input, EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics, CancellationToken cancellationToken, EmailReadWorkspace workspace,
        EmailProcessingBudget budget) {
        if (!input.CanSeek) throw new ArgumentException("Streaming MIME parsing requires a seekable source.", nameof(input));
        var parser = new MimeStreamingParser(input, options, diagnostics, cancellationToken, workspace, budget);
        long start = input.Position;
        long end = input.Length;
        parser.AnalyzeMessage(start, end, 0, "message");
        parser.DecodeExternalParts();
        byte[] skeleton = parser.CreateSkeleton(start, end);
        EmailDocument document = MimeParser.Parse(skeleton, options, diagnostics, cancellationToken, budget);
        parser.ApplyExternalContent(document);
        return document;
    }

    private void AnalyzeMessage(long start, long end, int depth, string location) {
        if (depth > _options.MaxNestedMessageDepth) return;
        HeaderSection section = ReadHeaders(start, end, location);
        AnalyzeEntity(section.Headers, section.Start, section.BodyStart, end, 0, location,
            defaultContentType: "text/plain", preferredBodyContentId: null,
            isRelatedSibling: false, isDefaultRelatedRoot: false);
    }

    private void AnalyzeEntity(IReadOnlyList<EmailHeader> headers, long headerStart, long bodyStart, long end,
        int depth, string location, string defaultContentType, string? preferredBodyContentId,
        bool isRelatedSibling, bool isDefaultRelatedRoot) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.MaxMimeDepth) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxMimeDepth), depth,
                _options.MaxMimeDepth);
        }
        _analyzedPartCount++;
        if (_analyzedPartCount > _options.MaxPartCount) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxPartCount), _analyzedPartCount,
                _options.MaxPartCount);
        }
        MimeHeaderParser.ReportDuplicateSingletonHeaders(headers, _diagnostics, location);

        MimeValue contentType = MimeValueParser.Parse(MimeHeaderParser.GetValue(headers, "Content-Type"),
            defaultContentType, _diagnostics, location);
        _sourceParts?.Add(new MimeSourcePart(headers, contentType.Value, headerStart, bodyStart, end, location));
        MimeValue disposition = MimeValueParser.Parse(MimeHeaderParser.GetValue(headers, "Content-Disposition"),
            string.Empty, _diagnostics, location);
        string? fileName = disposition.GetParameter("filename") ?? contentType.GetParameter("name");
        string? contentId = MimeHeaderParser.GetValue(headers, "Content-ID");
        string? contentLocation = MimeHeaderParser.GetValue(headers, "Content-Location");
        bool contentIdMatchesPreferred = !string.IsNullOrWhiteSpace(preferredBodyContentId)
            && MimeParser.ContentIdentifiersMatch(contentId, preferredBodyContentId);
        bool isPreferredRelatedBody = isDefaultRelatedRoot || contentIdMatchesPreferred;
        bool hasRelatedIdentity = !string.IsNullOrWhiteSpace(contentId) ||
            !string.IsNullOrWhiteSpace(contentLocation);
        bool attachmentDisposition = string.Equals(disposition.Value, "attachment",
            StringComparison.OrdinalIgnoreCase);

        if (contentType.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) &&
            !attachmentDisposition && string.IsNullOrWhiteSpace(fileName) &&
            (!isRelatedSibling || !hasRelatedIdentity || isPreferredRelatedBody)) {
            string? boundary = contentType.GetParameter("boundary");
            if (boundary == null) return;
            IReadOnlyList<Segment> parts = SplitMultipart(bodyStart, end, boundary, location);
            string childDefaultContentType = string.Equals(contentType.Value, "multipart/digest",
                StringComparison.OrdinalIgnoreCase) ? "message/rfc822" : "text/plain";
            bool isRelated = string.Equals(contentType.Value, "multipart/related",
                StringComparison.OrdinalIgnoreCase);
            string? childPreferredBodyContentId = isRelated
                ? MimeParser.TrimAngleBrackets(contentType.GetParameter("start"))
                : preferredBodyContentId;
            for (int index = 0; index < parts.Count; index++) {
                Segment part = parts[index];
                string partLocation = string.Concat(location, "/part[",
                    index.ToString(CultureInfo.InvariantCulture), "]");
                HeaderSection child = ReadHeaders(part.Start, part.End, partLocation);
                string? partPreferredBodyContentId = childPreferredBodyContentId;
                bool partIsDefaultRelatedRoot = isRelated && index == 0 &&
                    string.IsNullOrWhiteSpace(childPreferredBodyContentId);
                if (isRelated && string.IsNullOrWhiteSpace(partPreferredBodyContentId) && index == 0) {
                    partPreferredBodyContentId = MimeParser.TrimAngleBrackets(
                        MimeHeaderParser.GetValue(child.Headers, "Content-ID"));
                }
                AnalyzeEntity(child.Headers, child.Start, child.BodyStart, part.End, depth + 1, partLocation,
                    childDefaultContentType, partPreferredBodyContentId, isRelated, partIsDefaultRelatedRoot);
            }
            return;
        }

        bool isBodyCandidate = !attachmentDisposition && string.IsNullOrWhiteSpace(fileName) &&
            (!isRelatedSibling || !hasRelatedIdentity || isPreferredRelatedBody) &&
            (string.Equals(contentType.Value, "text/plain", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(contentType.Value, "text/html", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(contentType.Value, "text/rtf", StringComparison.OrdinalIgnoreCase));
        bool isBody = isBodyCandidate && ClaimBodySlot(contentType.Value);
        if (!isBody) CountAnalyzedAttachment();

        bool embedded = string.Equals(contentType.Value, "message/rfc822", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(contentType.Value, "message/global", StringComparison.OrdinalIgnoreCase);
        bool semantic = string.Equals(contentType.Value, "text/calendar", StringComparison.OrdinalIgnoreCase) ||
            VCardCodec.IsVCardContentType(contentType.Value, contentType.GetParameter("profile"));
        if (isBody || (!attachmentDisposition && string.IsNullOrWhiteSpace(fileName)) || embedded || semantic) return;

        _externalParts.Add(new ExternalPart(bodyStart, end,
            MimeHeaderParser.GetValue(headers, "Content-Transfer-Encoding"), fileName,
            contentType.Value, MimeParser.TrimAngleBrackets(MimeHeaderParser.GetValue(headers, "Content-ID")),
            MimeHeaderParser.GetValue(headers, "Content-Location"), location));
    }

    private bool ClaimBodySlot(string contentType) {
        if (string.Equals(contentType, "text/plain", StringComparison.OrdinalIgnoreCase)) {
            if (_hasTextBody) return false;
            _hasTextBody = true;
            return true;
        }
        if (string.Equals(contentType, "text/html", StringComparison.OrdinalIgnoreCase)) {
            if (_hasHtmlBody) return false;
            _hasHtmlBody = true;
            return true;
        }
        if (_hasRtfBody) return false;
        _hasRtfBody = true;
        return true;
    }

    private void CountAnalyzedAttachment() {
        _analyzedAttachmentCount++;
        if (_analyzedAttachmentCount > _options.MaxAttachmentCount) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxAttachmentCount),
                _analyzedAttachmentCount, _options.MaxAttachmentCount);
        }
    }

    private HeaderSection ReadHeaders(long start, long end, string location) {
        _input.Position = start;
        var capture = new byte[1];
        long headerEnd = end;
        while (TryReadLine(_input, end, capture, out LineInfo line)) {
            long headerBytes = line.Next - start;
            if (headerBytes > _options.MaxHeaderBytes) {
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes), headerBytes,
                    _options.MaxHeaderBytes);
            }
            if (line.Length == 0) {
                headerEnd = line.Next;
                break;
            }
        }
        int length = checked((int)(headerEnd - start));
        if (_sourceParts != null) _budget.CountDecodedPropertyBytes(length);
        byte[] bytes = ReadRange(start, length);
        var headers = new List<EmailHeader>();
        int bodyOffset = MimeHeaderParser.Parse(bytes, 0, bytes.Length, _options, headers, _diagnostics, location);
        return new HeaderSection(start, headers, checked(start + bodyOffset));
    }

    private IReadOnlyList<Segment> SplitMultipart(long start, long end, string boundary, string location) {
        byte[] marker = Encoding.ASCII.GetBytes(string.Concat("--", boundary));
        var capture = new byte[checked(marker.Length + 1024)];
        var parts = new List<Segment>();
        long partStart = -1;
        long previousContentEnd = start;
        bool found = false;
        bool closed = false;
        _input.Position = start;
        while (TryReadLine(_input, end, capture, out LineInfo line)) {
            if (IsBoundary(line, capture, marker, out bool closing)) {
                found = true;
                if (partStart >= 0) {
                    if (parts.Count >= _options.MaxPartCount) {
                        throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxPartCount),
                            parts.Count + 1, _options.MaxPartCount);
                    }
                    parts.Add(new Segment(partStart, Math.Max(partStart, previousContentEnd)));
                }
                if (closing) {
                    closed = true;
                    break;
                }
                partStart = line.Next;
                previousContentEnd = partStart;
            } else if (partStart >= 0) {
                previousContentEnd = line.ContentEnd;
            }
        }
        if (!closed && partStart >= 0) {
            parts.Add(new Segment(partStart, Math.Max(partStart, previousContentEnd)));
            _diagnostics.Add(new EmailDiagnostic(MimeParser.BoundaryNotClosedDiagnosticCode,
                string.Concat("Multipart boundary '", boundary, "' has no closing delimiter."),
                OfficeDiagnosticSeverity.Warning, location));
        }
        if (!found) {
            _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BOUNDARY_NOT_FOUND",
                string.Concat("Multipart boundary '", boundary, "' was not found."),
                OfficeDiagnosticSeverity.Error, location));
        }
        return parts;
    }

    private void DecodeExternalParts() {
        for (int index = 0; index < _externalParts.Count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            ExternalPart part = _externalParts[index];
            string? path = _options.IncludeAttachmentContent ? _workspace!.CreateContentPath() : null;
            try {
                long decodedLength;
                if (path != null) {
                    using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read,
                               81920, FileOptions.SequentialScan)) {
                        decodedLength = DecodePart(part, output);
                    }
                } else {
                    decodedLength = DecodePart(part, Stream.Null);
                }
                EnsureAttachmentLimits(decodedLength);
                _budget.CountAttachmentBytes(decodedLength);
                part.Length = decodedLength;
                if (path != null) {
                    part.Source = _workspace!.RegisterContent(
                        string.Concat("mime/", index.ToString("D8", CultureInfo.InvariantCulture)),
                        path, decodedLength);
                }
            } catch {
                if (path != null && File.Exists(path)) File.Delete(path);
                throw;
            }
        }
    }

    private long DecodePart(ExternalPart part, Stream output) {
        string encoding = (part.TransferEncoding ?? string.Empty).Trim().ToLowerInvariant();
        switch (encoding) {
            case "base64":
                Base64Analysis analysis = AnalyzeBase64(part.Start, part.End);
                if (!analysis.IsValid && TryFindTrailingText(part.Start, part.End, out long payloadEnd)) {
                    _diagnostics.Add(MimeTextCodec.CreateBase64TrailingTextDiagnostic(part.End - payloadEnd, part.Location));
                    return DecodeBase64(part.Start, payloadEnd, output);
                }
                if (!analysis.IsValid) {
                    _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_INVALID",
                        "The invalid Base64 payload was preserved without decoding.",
                        OfficeDiagnosticSeverity.Error, part.Location));
                    part.IsUndecoded = true;
                    return CopyRaw(part.Start, part.End, output);
                }
                if (analysis.RecoveredPadding) {
                    _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_PADDING_RECOVERED",
                        "Missing Base64 padding was recovered.", OfficeDiagnosticSeverity.Warning, part.Location));
                }
                return DecodeBase64(part.Start, part.End, output);
            case "quoted-printable":
                return DecodeQuotedPrintable(part.Start, part.End, output, part.Location);
            case "7bit":
            case "8bit":
            case "binary":
            case "":
                return CopyRaw(part.Start, part.End, output);
            default:
                if (MimeUuencodeCodec.IsEncoding(encoding) && TryDecodeUuencode(part.Start, part.End, null, out long measured)) {
                    EnsureCurrentAttachmentLimit(measured);
                    TryDecodeUuencode(part.Start, part.End, output, out measured);
                    return measured;
                }
                _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN",
                    string.Concat("Transfer encoding '", encoding, "' was preserved without decoding."),
                    OfficeDiagnosticSeverity.Warning, part.Location));
                part.IsUndecoded = true;
                return CopyRaw(part.Start, part.End, output);
        }
    }

    private bool TryFindTrailingText(long start, long end, out long payloadEnd) {
        var scanner = new MimeBase64Payload();
        ReadBlocks(start, end, scanner.Append);
        bool found = scanner.TryComplete(out long payloadLength);
        payloadEnd = start + payloadLength;
        return found;
    }

    private bool TryDecodeUuencode(long start, long end, Stream? output, out long decodedLength) {
        var decoder = new MimeUuencodeCodec(output);
        ReadBlocks(start, end, decoder.Append);
        bool complete = decoder.TryComplete();
        decodedLength = decoder.DecodedLength;
        return complete;
    }

    private void ReadBlocks(long start, long end, Action<byte[], int, int> append) {
        _input.Position = start;
        var buffer = new byte[64 * 1024];
        while (_input.Position < end) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = _input.Read(buffer, 0, (int)Math.Min(buffer.Length, end - _input.Position));
            if (read == 0) throw new EndOfStreamException("The MIME attachment ended unexpectedly.");
            append(buffer, 0, read);
        }
    }

    private Base64Analysis AnalyzeBase64(long start, long end) {
        _input.Position = start;
        var buffer = new byte[64 * 1024];
        var analysis = new OfficeBase64.MimeAnalysis();
        while (_input.Position < end) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = _input.Read(buffer, 0, (int)Math.Min(buffer.Length, end - _input.Position));
            if (read == 0) throw new EndOfStreamException("The MIME attachment ended unexpectedly.");
            analysis.Append(buffer, 0, read);
            if (analysis.HasInvalidData) break;
        }
        return new Base64Analysis(analysis.IsValid, analysis.RecoveredPadding);
    }

    private long DecodeBase64(long start, long end, Stream output) {
        _input.Position = start;
        var input = new byte[64 * 1024];
        var compact = new byte[64 * 1024];
        var decoded = new byte[48 * 1024];
        int count = 0;
        long written = 0;
        while (_input.Position < end) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = _input.Read(input, 0, (int)Math.Min(input.Length, end - _input.Position));
            if (read == 0) throw new EndOfStreamException("The MIME attachment ended unexpectedly.");
            int available = OfficeBase64.CompactMime(input, 0, read, input, 0);
            int offset = 0;
            while (offset < available) {
                int take = Math.Min(available - offset, compact.Length - count);
                Buffer.BlockCopy(input, offset, compact, count, take);
                count += take;
                offset += take;
                if (count == compact.Length) {
                    WriteBase64Block(compact, count, decoded, output, ref written);
                    count = 0;
                }
            }
        }
        if (count > 0) {
            while (count % 4 != 0) compact[count++] = (byte)'=';
            WriteBase64Block(compact, count, decoded, output, ref written);
        }
        return written;
    }

    private void WriteBase64Block(byte[] compact, int count, byte[] decoded, Stream output, ref long written) {
        if (!OfficeBase64.TryDecodeBlock(compact, count, decoded, out int bytes))
            throw new InvalidDataException("The validated MIME Base64 attachment could not be decoded.");
        written = checked(written + bytes);
        EnsureCurrentAttachmentLimit(written);
        output.Write(decoded, 0, bytes);
    }

    private long DecodeQuotedPrintable(long start, long end, Stream output, string location) {
        _input.Position = start;
        long written = 0;
        bool invalid = false;
        var literal = new byte[64 * 1024];
        while (_input.Position < end) {
            _cancellationToken.ThrowIfCancellationRequested();
            int count = _input.ReadBeforeEquals(end, literal);
            if (count != 0) {
                if (count > _options.MaxAttachmentBytes - written ||
                    count > _options.MaxTotalAttachmentBytes - _totalAttachmentBytes - written) {
                    // Retain the byte-exact failure position and observed limit value on the exceptional path.
                    for (int index = 0; index < count; index++) WriteDecoded(output, literal[index], ref written);
                } else {
                    written = checked(written + count);
                    output.Write(literal, 0, count);
                }
                continue;
            }
            int current = _input.ReadByte();
            if (current < 0) break;
            if (current != '=') {
                WriteDecoded(output, (byte)current, ref written);
                continue;
            }
            long afterEquals = _input.Position;
            int first = _input.Position < end ? _input.ReadByte() : -1;
            if (first == '\n') continue;
            if (first == '\r' && _input.Position < end) {
                int second = _input.ReadByte();
                if (second == '\n') continue;
            }
            _input.Position = afterEquals;
            first = _input.Position < end ? _input.ReadByte() : -1;
            int secondHex = _input.Position < end ? _input.ReadByte() : -1;
            if (first >= 0 && secondHex >= 0 && TryHex((byte)first, out int high) &&
                TryHex((byte)secondHex, out int low)) {
                WriteDecoded(output, (byte)((high << 4) | low), ref written);
                continue;
            }
            _input.Position = afterEquals;
            WriteDecoded(output, (byte)'=', ref written);
            invalid = true;
        }
        if (invalid) {
            _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_QUOTED_PRINTABLE_INVALID",
                "An invalid quoted-printable escape was preserved.", OfficeDiagnosticSeverity.Warning, location));
        }
        return written;
    }

    private long CopyRaw(long start, long end, Stream output) {
        _input.Position = start;
        var buffer = new byte[81920];
        long remaining = end - start;
        long written = 0;
        while (remaining > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = _input.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read == 0) throw new EndOfStreamException("The MIME entity ended unexpectedly.");
            written = checked(written + read);
            EnsureCurrentAttachmentLimit(written);
            output.Write(buffer, 0, read);
            remaining -= read;
        }
        return written;
    }

    private void WriteDecoded(Stream output, byte value, ref long written) {
        written = checked(written + 1);
        EnsureCurrentAttachmentLimit(written);
        output.WriteByte(value);
    }

    private void EnsureCurrentAttachmentLimit(long currentLength) {
        if (currentLength > _options.MaxAttachmentBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxAttachmentBytes), currentLength,
                _options.MaxAttachmentBytes);
        }
        long total = checked(_totalAttachmentBytes + currentLength);
        if (total > _options.MaxTotalAttachmentBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxTotalAttachmentBytes), total,
                _options.MaxTotalAttachmentBytes);
        }
    }

    private void EnsureAttachmentLimits(long length) {
        if (length > _options.MaxAttachmentBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxAttachmentBytes), length,
                _options.MaxAttachmentBytes);
        }
        long total = checked(_totalAttachmentBytes + length);
        if (total > _options.MaxTotalAttachmentBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxTotalAttachmentBytes), total,
                _options.MaxTotalAttachmentBytes);
        }
        _totalAttachmentBytes = total;
    }

    private byte[] CreateSkeleton(long start, long end) {
        _externalParts.Sort((left, right) => left.Start.CompareTo(right.Start));
        using (var output = new MemoryStream()) {
            long cursor = start;
            foreach (ExternalPart part in _externalParts) {
                if (part.Start < cursor) throw new InvalidDataException("Streaming MIME attachment ranges overlap.");
                CopyRange(cursor, part.Start, output);
                cursor = part.End;
            }
            CopyRange(cursor, end, output);
            if (output.Length > _options.MaxInputBytes) {
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), output.Length,
                    _options.MaxInputBytes);
            }
            return output.ToArray();
        }
    }

    private void CopyRange(long start, long end, Stream output) {
        _input.Position = start;
        var buffer = new byte[81920];
        long remaining = end - start;
        while (remaining > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = _input.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read == 0) throw new EndOfStreamException("The MIME artifact ended unexpectedly.");
            output.Write(buffer, 0, read);
            remaining -= read;
        }
    }

    private void ApplyExternalContent(EmailDocument document) {
        int searchStart = 0;
        foreach (ExternalPart part in _externalParts) {
            int match = -1;
            for (int index = searchStart; index < document.Attachments.Count; index++) {
                EmailAttachment candidate = document.Attachments[index];
                if (string.Equals(candidate.FileName, part.FileName, StringComparison.Ordinal) &&
                    string.Equals(candidate.ContentType, part.ContentType, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(candidate.ContentId, part.ContentId, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(candidate.ContentLocation, part.ContentLocation, StringComparison.Ordinal)) {
                    match = index;
                    break;
                }
            }
            if (match < 0) {
                _diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_STREAMING_ATTACHMENT_MAP_FAILED",
                    "A streamed MIME attachment could not be mapped back to the projected document.",
                    OfficeDiagnosticSeverity.Error, part.Location));
                continue;
            }
            EmailAttachment attachment = document.Attachments[match];
            attachment.Content = null;
            attachment.ContentSource = part.Source;
            attachment.Length = part.Length;
            if (part.IsUndecoded) attachment.MarkContentUndecoded();
            searchStart = match + 1;
        }
    }

    private byte[] ReadRange(long start, int count) {
        var result = new byte[count];
        _input.Position = start;
        int total = 0;
        while (total < count) {
            int read = _input.Read(result, total, count - total);
            if (read == 0) throw new EndOfStreamException("The MIME header is truncated.");
            total += read;
        }
        return result;
    }

    private bool TryReadLine(MimeReadCursor input, long end, byte[] capture, out LineInfo line) {
        if (input.Position >= end) {
            line = default;
            return false;
        }
        long start = input.Position;
        int length = 0;
        int captured = 0;
        while (input.Position < end) {
            if ((length & 0xFFFF) == 0) _cancellationToken.ThrowIfCancellationRequested();
            int current = input.ReadByte();
            if (current < 0) break;
            if (current == '\r' || current == '\n') {
                long contentEnd = input.Position - 1;
                if (current == '\r' && input.Position < end) {
                    int next = input.ReadByte();
                    if (next != '\n') input.Position--;
                }
                line = new LineInfo(start, contentEnd, input.Position, length, captured);
                return true;
            }
            if (captured < capture.Length) capture[captured++] = (byte)current;
            length++;
        }
        line = new LineInfo(start, input.Position, input.Position, length, captured);
        return true;
    }

    private static bool IsBoundary(LineInfo line, byte[] captured, byte[] marker, out bool closing) {
        closing = false;
        if (line.Length < marker.Length || line.CapturedLength != line.Length) return false;
        for (int index = 0; index < marker.Length; index++) {
            if (captured[index] != marker[index]) return false;
        }
        int position = marker.Length;
        if (position + 2 <= line.Length && captured[position] == '-' && captured[position + 1] == '-') {
            closing = true;
            position += 2;
        }
        while (position < line.Length && (captured[position] == ' ' || captured[position] == '\t')) position++;
        return position == line.Length;
    }

    private static bool TryHex(byte value, out int decoded) {
        if (value >= '0' && value <= '9') { decoded = value - '0'; return true; }
        if (value >= 'A' && value <= 'F') { decoded = value - 'A' + 10; return true; }
        if (value >= 'a' && value <= 'f') { decoded = value - 'a' + 10; return true; }
        decoded = 0;
        return false;
    }

    private readonly struct HeaderSection {
        internal HeaderSection(long start, IReadOnlyList<EmailHeader> headers, long bodyStart) {
            Start = start;
            Headers = headers;
            BodyStart = bodyStart;
        }
        internal long Start { get; }
        internal IReadOnlyList<EmailHeader> Headers { get; }
        internal long BodyStart { get; }
    }

    internal sealed class MimeSourcePart {
        internal MimeSourcePart(IReadOnlyList<EmailHeader> headers, string contentType, long headerStart, long bodyStart, long end, string location) {
            Headers = headers; ContentType = contentType; HeaderStart = headerStart; BodyStart = bodyStart; End = end; Location = location;
        }
        internal IReadOnlyList<EmailHeader> Headers { get; }
        internal string ContentType { get; }
        internal long HeaderStart { get; }
        internal long BodyStart { get; }
        internal long End { get; }
        internal string Location { get; }
    }

    private readonly struct Segment {
        internal Segment(long start, long end) { Start = start; End = end; }
        internal long Start { get; }
        internal long End { get; }
    }

    private readonly struct LineInfo {
        internal LineInfo(long start, long contentEnd, long next, int length, int capturedLength) {
            Start = start;
            ContentEnd = contentEnd;
            Next = next;
            Length = length;
            CapturedLength = capturedLength;
        }
        internal long Start { get; }
        internal long ContentEnd { get; }
        internal long Next { get; }
        internal int Length { get; }
        internal int CapturedLength { get; }
    }

    private sealed class ExternalPart {
        internal ExternalPart(long start, long end, string? transferEncoding, string? fileName,
            string contentType, string? contentId, string? contentLocation, string location) {
            Start = start;
            End = end;
            TransferEncoding = transferEncoding;
            FileName = fileName;
            ContentType = contentType;
            ContentId = contentId;
            ContentLocation = contentLocation;
            Location = location;
        }
        internal long Start { get; }
        internal long End { get; }
        internal string? TransferEncoding { get; }
        internal string? FileName { get; }
        internal string ContentType { get; }
        internal string? ContentId { get; }
        internal string? ContentLocation { get; }
        internal string Location { get; }
        internal long Length { get; set; }
        internal bool IsUndecoded { get; set; }
        internal IEmailContentSource? Source { get; set; }
    }

    private readonly struct Base64Analysis {
        internal Base64Analysis(bool isValid, bool recoveredPadding) {
            IsValid = isValid;
            RecoveredPadding = recoveredPadding;
        }
        internal bool IsValid { get; }
        internal bool RecoveredPadding { get; }
    }
}
