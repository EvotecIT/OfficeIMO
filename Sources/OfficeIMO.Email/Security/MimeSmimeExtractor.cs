namespace OfficeIMO.Email;

internal enum OpaqueCmsContentKind {
    Unknown = 0,
    SignedData = 1,
    EnvelopedData = 2
}

internal static class MimeSmimeExtractor {
    internal static OpaqueCmsContentKind ClassifyOpaqueCms(EmailDocument document,
        long maximumCmsBytes, long maximumContentBytes, List<EmailDiagnostic> diagnostics) {
        if (document.Protection.Kind != EmailProtectionKind.SmimeOpaque ||
            !TryExtract(document, maximumCmsBytes, maximumContentBytes, diagnostics,
                out ExtractedSmimePayload? payload)) return OpaqueCmsContentKind.Unknown;
        return ClassifyCmsContentInfo(payload!.EncodedCms);
    }

    private static OpaqueCmsContentKind ClassifyCmsContentInfo(byte[] encodedCms) {
        int offset = 0;
        if (!TryReadAsn1Element(encodedCms, ref offset, encodedCms.Length, 0x30, out int sequenceLength)) {
            return OpaqueCmsContentKind.Unknown;
        }
        if (sequenceLength >= 0 && sequenceLength > encodedCms.Length - offset) {
            return OpaqueCmsContentKind.Unknown;
        }
        int sequenceEnd = sequenceLength < 0
            ? encodedCms.Length
            : offset + sequenceLength;
        if (
            !TryReadAsn1Element(encodedCms, ref offset, encodedCms.Length, 0x06, out int oidLength) ||
            oidLength != 9 || offset + oidLength > sequenceEnd) {
            return OpaqueCmsContentKind.Unknown;
        }
        byte[] prefix = { 0x2A, 0x86, 0x48, 0x86, 0xF7, 0x0D, 0x01, 0x07 };
        for (int index = 0; index < prefix.Length; index++) {
            if (encodedCms[offset + index] != prefix[index]) return OpaqueCmsContentKind.Unknown;
        }
        return encodedCms[offset + 8] == 0x02
            ? OpaqueCmsContentKind.SignedData
            : encodedCms[offset + 8] == 0x03
                ? OpaqueCmsContentKind.EnvelopedData
                : OpaqueCmsContentKind.Unknown;
    }

    /// <summary>
    /// Reads the message inside an opaque signature. The signature is not verified, and encrypted or detached
    /// content returns null. The content is read into memory with the limits and policy of <paramref name="options"/>.
    /// </summary>
    internal static EmailDocument? TryReadUnverifiedSignedContent(EmailDocument document, EmailLoadOptions options, int enclosingMessages,
        List<EmailDiagnostic> diagnostics, CancellationToken cancellationToken) {
        if (document.Protection.Kind != EmailProtectionKind.SmimeOpaque) return null;
        EmailLoadOptions inner = options.Clone();
        // A signature inside this one is read from the content's own bytes, and the result must outlive its reader.
        inner.SourceStaysInStore = false;
        inner.ContentStorage = EmailReadContentStorage.Memory;
        inner.SourceName = null;
        // The messages around this one count towards the limit too.
        inner.MaxNestedMessageDepth = Math.Max(0, inner.MaxNestedMessageDepth - enclosingMessages);
        inner.OnReport = null;
        ExtractedSmimePayload? payload;
        try {
            if (!TryExtract(document, inner.MaxInputBytes, inner.MaxInputBytes, diagnostics, out payload)) return null;
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_SMIME_PAYLOAD_UNAVAILABLE",
                "The signed content was not read: " + exception.Message, OfficeDiagnosticSeverity.Warning, "message/protection"));
            return null;
        }
        if (payload!.EncodedCms.Length == 0) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_SMIME_PAYLOAD_UNAVAILABLE",
                "The signed content was not read because attachment content is not loaded.", OfficeDiagnosticSeverity.Warning, "message/protection"));
            return null;
        }
        return ProtectedMimeContent.TryParse(TryReadEncapsulatedContent(payload.EncodedCms), inner, diagnostics,
            "EMAIL_SMIME_CONTENT_PARSE_FAILED", "message/protection/signed-content", cancellationToken);
    }

    /// <summary>Returns the data a CMS SignedData structure carries, or null when it carries none or is malformed.</summary>
    internal static byte[]? TryReadEncapsulatedContent(byte[] encodedCms) {
        if (ClassifyCmsContentInfo(encodedCms) != OpaqueCmsContentKind.SignedData) return null;
        // Every element has to end inside the ones around it.
        int offset = 0, limit = encodedCms.Length;
        if (!TryEnterAsn1Element(encodedCms, ref offset, ref limit, 0x30) ||
            !TrySkipAsn1Element(encodedCms, ref offset, limit, 0) ||                  // signedData content type
            !TryEnterAsn1Element(encodedCms, ref offset, ref limit, 0xA0) ||
            !TryEnterAsn1Element(encodedCms, ref offset, ref limit, 0x30) ||
            !TrySkipAsn1Element(encodedCms, ref offset, limit, 0) ||                  // version
            !TrySkipAsn1Element(encodedCms, ref offset, limit, 0) ||                  // digest algorithms
            !TryEnterAsn1Element(encodedCms, ref offset, ref limit, 0x30) ||              // encapsulated content
            !TryReadAsn1Element(encodedCms, ref offset, limit, 0x06, out int typeLength) || typeLength != 9 ||
            encodedCms[offset + 7] != 0x07 || encodedCms[offset + 8] != 0x01) return null;
        offset += typeLength;
        if (!TryEnterAsn1Element(encodedCms, ref offset, ref limit, 0xA0) || offset == limit) return null;
        using var content = new MemoryStream();
        return TryAppendOctets(encodedCms, ref offset, limit, content, 0) ? content.ToArray() : null;
    }

    /// <summary>Appends one octet string, which signing software may split into nested chunks.</summary>
    private static bool TryAppendOctets(byte[] source, ref int offset, int limit, MemoryStream output, int depth) {
        if (offset >= limit || depth > MaximumOctetStringDepth) return false;
        if (source[offset] == 0x04) {
            if (!TryReadAsn1Element(source, ref offset, limit, 0x04, out int primitiveLength) || primitiveLength < 0) return false;
            output.Write(source, offset, primitiveLength);
            offset += primitiveLength;
            return true;
        }
        if (!TryReadAsn1Element(source, ref offset, limit, 0x24, out int length)) return false;
        int end = length < 0 ? limit : offset + length;
        while (offset < end) {
            if (length < 0 && TryReadEndOfContents(source, ref offset, end)) return true;
            if (!TryAppendOctets(source, ref offset, end, output, depth + 1)) return false;
        }
        return length >= 0 && offset == end;
    }

    private static bool TrySkipAsn1Element(byte[] source, ref int offset, int limit, int depth) {
        if (offset >= limit || depth > MaximumOctetStringDepth ||
            !TryReadAsn1Element(source, ref offset, limit, source[offset], out int length)) return false;
        if (length >= 0) {
            offset += length;
            return true;
        }
        while (!TryReadEndOfContents(source, ref offset, limit)) {
            if (!TrySkipAsn1Element(source, ref offset, limit, depth + 1)) return false;
        }
        return true;
    }

    private static bool TryReadEndOfContents(byte[] source, ref int offset, int limit) {
        if (offset + 2 > limit || source[offset] != 0 || source[offset + 1] != 0) return false;
        offset += 2;
        return true;
    }

    private const int MaximumOctetStringDepth = 16;

    /// <summary>Reads the start of an element and lowers the limit to its end when it states a length.</summary>
    private static bool TryEnterAsn1Element(byte[] source, ref int offset, ref int limit, byte expectedTag) {
        if (!TryReadAsn1Element(source, ref offset, limit, expectedTag, out int length)) return false;
        if (length >= 0) limit = offset + length;
        return true;
    }

    private static bool TryReadAsn1Element(byte[] source, ref int offset, int limit, byte expectedTag,
        out int length) {
        length = 0;
        if (offset >= limit || source[offset++] != expectedTag || offset >= limit) {
            return false;
        }
        byte first = source[offset++];
        if ((first & 0x80) == 0) {
            length = first;
            return length <= limit - offset;
        }
        int lengthBytes = first & 0x7F;
        if (lengthBytes == 0) {
            length = -1;
            return true;
        }
        if (lengthBytes > 4 || lengthBytes > limit - offset) return false;
        int value = 0;
        for (int index = 0; index < lengthBytes; index++) {
            if (value > (int.MaxValue >> 8)) return false;
            value = (value << 8) | source[offset++];
        }
        length = value;
        return length <= limit - offset;
    }

    internal static bool TryExtract(
        EmailDocument document,
        long maximumCmsBytes,
        long maximumContentBytes,
        List<EmailDiagnostic> diagnostics,
        out ExtractedSmimePayload? payload) {
        payload = null;
        if (document.RawSource != null && document.Format == EmailFileFormat.Eml) {
            try {
                if (TryExtractFromMime(document.RawSource, maximumCmsBytes, maximumContentBytes,
                        diagnostics, out payload)) {
                    return true;
                }
            } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
                diagnostics.Add(new EmailDiagnostic(
                    "EMAIL_SMIME_PAYLOAD_UNAVAILABLE",
                    "The retained S/MIME payload could not be read: " + exception.Message,
                    OfficeDiagnosticSeverity.Error,
                    "message/protection"));
                return false;
            }
        }

        EmailAttachment? attachment = document.Protection.PayloadAttachment;
        if (attachment == null) return false;
        try {
            byte[] encoded = ReadAttachment(attachment, maximumCmsBytes);
            if (document.Protection.Kind == EmailProtectionKind.SmimeClearSigned ||
                (attachment.ContentType ?? string.Empty)
                    .IndexOf("multipart/signed", StringComparison.OrdinalIgnoreCase) >= 0) {
                if (TryExtractFromMime(encoded, maximumCmsBytes, maximumContentBytes,
                        diagnostics, out payload)) return true;
                diagnostics.Add(new EmailDiagnostic(
                    "EMAIL_SMIME_SIGNED_ENTITY_INVALID",
                    "The retained Outlook S/MIME attachment is not a complete multipart/signed MIME entity.",
                    OfficeDiagnosticSeverity.Error,
                    "message/protection/payload"));
                return false;
            }
            payload = new ExtractedSmimePayload(encoded, null);
            return true;
        } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
            diagnostics.Add(new EmailDiagnostic(
                "EMAIL_SMIME_PAYLOAD_UNAVAILABLE",
                "The projected S/MIME payload could not be read: " + exception.Message,
                OfficeDiagnosticSeverity.Error,
                "message/protection"));
            return false;
        }
    }

    private static bool TryExtractFromMime(
        byte[] source,
        long maximumCmsBytes,
        long maximumContentBytes,
        List<EmailDiagnostic> diagnostics,
        out ExtractedSmimePayload? payload) {
        payload = null;
        var headers = new List<EmailHeader>();
        EmailLoadOptions options = EmailLoadOptions.Defaults;
        int bodyOffset = MimeHeaderParser.Parse(
            source,
            0,
            source.Length,
            options,
            headers,
            diagnostics,
            "message");
        MimeValue contentType = MimeValueParser.ParseContentType(
            headers,
            "text/plain",
            diagnostics,
            "message");
        string? transferEncoding = MimeHeaderParser.GetValue(headers, "Content-Transfer-Encoding");
        int bodyCount = source.Length - bodyOffset;

        if (string.Equals(contentType.Value, "multipart/signed", StringComparison.OrdinalIgnoreCase) &&
            (contentType.GetParameter("protocol") ?? string.Empty)
                .IndexOf("pkcs7-signature", StringComparison.OrdinalIgnoreCase) >= 0) {
            string? boundary = contentType.GetParameter("boundary");
            if (boundary == null) return false;
            var state = new MimeParserState(options, diagnostics, CancellationToken.None);
            List<ArraySegment<byte>> parts = MimeParser.SplitMultipart(
                source,
                bodyOffset,
                bodyCount,
                boundary,
                state,
                "message");
            if (parts.Count < 2) {
                diagnostics.Add(new EmailDiagnostic(
                    "EMAIL_SMIME_MULTIPART_INCOMPLETE",
                    "The S/MIME multipart/signed entity does not contain both content and signature parts.",
                    OfficeDiagnosticSeverity.Error,
                    "message"));
                return false;
            }

            if (parts[0].Count > maximumContentBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxContentBytes", maximumContentBytes, message: "The S/MIME signed content exceeds the configured CMS content limit.");
            }
            byte[] signedEntity = Copy(parts[0]);
            byte[] signature = DecodePart(parts[1], source, options, diagnostics,
                "message/signature", maximumCmsBytes);
            payload = new ExtractedSmimePayload(signature, signedEntity);
            return true;
        }

        if (string.Equals(contentType.Value, "application/pkcs7-mime", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(contentType.Value, "application/x-pkcs7-mime", StringComparison.OrdinalIgnoreCase)) {
            byte[] encoded = DecodeTransferPart(source, bodyOffset, bodyCount,
                transferEncoding, diagnostics, "message", maximumCmsBytes);
            payload = new ExtractedSmimePayload(encoded, null);
            return true;
        }
        return false;
    }

    internal static byte[] DecodePart(
        ArraySegment<byte> part,
        byte[] source,
        EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics,
        string location,
        long maximumBytes) {
        var headers = new List<EmailHeader>();
        int bodyOffset = MimeHeaderParser.Parse(
            source,
            part.Offset,
            part.Count,
            options,
            headers,
            diagnostics,
            location);
        int end = part.Offset + part.Count;
        return DecodeTransferPart(
            source,
            bodyOffset,
            Math.Max(0, end - bodyOffset),
            MimeHeaderParser.GetValue(headers, "Content-Transfer-Encoding"),
            diagnostics,
            location,
            maximumBytes);
    }

    private static byte[] DecodeTransferPart(
        byte[] source,
        int offset,
        int count,
        string? transferEncoding,
        IList<EmailDiagnostic> diagnostics,
        string location,
        long maximumBytes) {
        var preflightDiagnostics = new List<EmailDiagnostic>();
        long decodedLength = MimeTextCodec.GetDecodedLength(
            source, offset, count, transferEncoding, preflightDiagnostics, location);
        if (decodedLength > maximumBytes) {
            foreach (EmailDiagnostic diagnostic in preflightDiagnostics) diagnostics.Add(diagnostic);
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxEncodedBytes", maximumBytes, message: "The S/MIME payload exceeds the configured CMS limit.");
        }
        byte[] body = Copy(source, offset, count);
        byte[] decoded = MimeTextCodec.DecodeTransfer(body, transferEncoding, diagnostics, location);
        if (decoded.LongLength > maximumBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxEncodedBytes", maximumBytes, message: "The S/MIME payload exceeds the configured CMS limit.");
        }
        return decoded;
    }

    private static byte[] ReadAttachment(EmailAttachment attachment, long maximumBytes) {
        if (attachment.Content != null) {
            if (attachment.Content.LongLength > maximumBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxEncodedBytes", maximumBytes, message: "The S/MIME payload exceeds the configured CMS limit.");
            }
            return (byte[])attachment.Content.Clone();
        }
        using Stream stream = attachment.OpenContentStream();
        return EmailByteReader.ReadAll(stream, maximumBytes, CancellationToken.None);
    }

    private static byte[] Copy(ArraySegment<byte> value) => Copy(value.Array!, value.Offset, value.Count);

    private static byte[] Copy(byte[] source, int offset, int count) {
        var result = new byte[count];
        Buffer.BlockCopy(source, offset, result, 0, count);
        return result;
    }

    internal static bool TryCanonicalizeLineEndings(
        byte[] source,
        long maximumBytes,
        out byte[] canonical) {
        canonical = source;
        long length = source.LongLength;
        bool changed = false;
        for (int index = 0; index < source.Length; index++) {
            if (source[index] == '\r') {
                if (index + 1 < source.Length && source[index + 1] == '\n') {
                    index++;
                } else {
                    length++;
                    changed = true;
                }
            } else if (source[index] == '\n') {
                length++;
                changed = true;
            }
            if (length > maximumBytes || length > int.MaxValue) return false;
        }
        if (!changed) return false;

        canonical = new byte[(int)length];
        int output = 0;
        for (int index = 0; index < source.Length; index++) {
            byte value = source[index];
            if (value == '\r') {
                canonical[output++] = (byte)'\r';
                if (index + 1 < source.Length && source[index + 1] == '\n') {
                    canonical[output++] = (byte)'\n';
                    index++;
                } else {
                    canonical[output++] = (byte)'\n';
                }
            } else if (value == '\n') {
                canonical[output++] = (byte)'\r';
                canonical[output++] = (byte)'\n';
            } else {
                canonical[output++] = value;
            }
        }
        return true;
    }

    internal sealed class ExtractedSmimePayload {
        internal ExtractedSmimePayload(byte[] encodedCms, byte[]? detachedContent) {
            EncodedCms = encodedCms;
            DetachedContent = detachedContent;
        }

        internal byte[] EncodedCms { get; }
        internal byte[]? DetachedContent { get; }
    }
}
