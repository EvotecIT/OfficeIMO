using OfficeIMO.Core.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Email;

internal static class MimeTextCodec {
    private static readonly Regex EncodedWordPattern = new Regex(
        @"=\?([^?\s]+)\?([bBqQ])\?([^?]*)\?=",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);
    private static readonly Regex EncodedWordSeparatorPattern = new Regex(
        @"(?<=\?=)[ \t\r\n]+(?==\?)",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    /// <summary>Readable text followed a complete base64 payload.</summary>
    internal const string Base64TrailingTextDiagnosticCode = "EMAIL_MIME_BASE64_TRAILING_TEXT";

    internal static bool ContainsEncodedWord(string value) =>
        !string.IsNullOrEmpty(value) && value.IndexOf("=?", StringComparison.Ordinal) >= 0 && EncodedWordPattern.IsMatch(value);

    internal static string DecodeHeader(string value, IList<EmailDiagnostic> diagnostics, string location) {
        if (string.IsNullOrEmpty(value) || value.IndexOf("=?", StringComparison.Ordinal) < 0) return value;

        try {
            string adjacentWords = EncodedWordSeparatorPattern.Replace(value, string.Empty);
            // Mailers split a multi-byte character (UTF-8, Shift-JIS) or an ISO-2022-JP escape sequence across adjacent
            // encoded-words, so the bytes of adjacent words in one charset are joined before decoding.
            var result = new StringBuilder(adjacentWords.Length);
            var pending = new List<byte>();
            string? pendingCharset = null;
            int position = 0;
            foreach (Match match in EncodedWordPattern.Matches(adjacentWords)) {
                string charset = StripLanguage(match.Groups[1].Value);
                if (pendingCharset != null && (match.Index != position ||
                    !string.Equals(NormalizeCharset(charset), NormalizeCharset(pendingCharset), StringComparison.OrdinalIgnoreCase))) {
                    result.Append(DecodeText(pending.ToArray(), pendingCharset, diagnostics, location));
                    pending.Clear();
                    pendingCharset = null;
                }
                result.Append(adjacentWords, position, match.Index - position);
                string payload = match.Groups[3].Value;
                pending.AddRange(string.Equals(match.Groups[2].Value, "B", StringComparison.OrdinalIgnoreCase)
                    ? DecodeBase64(payload, diagnostics, location)
                    : DecodeQuotedPrintable(Encoding.ASCII.GetBytes(payload.Replace('_', ' ')), true, diagnostics, location));
                pendingCharset = charset;
                position = match.Index + match.Length;
            }
            if (pendingCharset != null) result.Append(DecodeText(pending.ToArray(), pendingCharset, diagnostics, location));
            result.Append(adjacentWords, position, adjacentWords.Length - position);
            return result.ToString();
        } catch (Exception ex) when (ex is FormatException || ex is ArgumentException) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_ENCODED_WORD_INVALID", ex.Message, OfficeDiagnosticSeverity.Warning, location));
            return value;
        }
    }

    // RFC 2231 section 5 allows a language after the charset of an encoded-word: =?UTF-8*ja?B?...?=.
    private static string StripLanguage(string charset) {
        int star = charset.IndexOf('*');
        return star > 0 ? charset.Substring(0, star) : charset;
    }

    internal static string DecodeText(byte[] bytes, string? charset, IList<EmailDiagnostic> diagnostics, string location) {
        if (string.IsNullOrWhiteSpace(charset)) {
            try {
                return new UTF8Encoding(false, true).GetString(bytes);
            } catch (DecoderFallbackException) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_CHARSET_GUESSED",
                    "The charsetless text was not valid UTF-8; Windows-1252 recovery was used.",
                    OfficeDiagnosticSeverity.Warning, location));
                return DecodeWindows1252(bytes);
            }
        }

        string normalized = NormalizeCharset(charset!);
        try {
            switch (normalized) {
                case "us-ascii":
                case "ascii":
                case "utf-8":
                case "utf8":
                    return DecodeDeclared(bytes, normalized, diagnostics, location);
                case "utf-16":
                case "unicode":
                    return Encoding.Unicode.GetString(bytes);
                case "utf-16be":
                    return Encoding.BigEndianUnicode.GetString(bytes);
                case "iso-8859-1":
                case "latin1":
                case "latin-1":
                    return DecodeLatin1(bytes);
                case "windows-1252":
                case "cp1252":
                    return DecodeWindows1252(bytes);
                default:
                    return DecodeDeclared(bytes, normalized, diagnostics, location);
            }
        } catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_CHARSET_UNSUPPORTED",
                string.Concat("Charset '", normalized, "' is unavailable; UTF-8 fallback was used."),
                OfficeDiagnosticSeverity.Warning, location));
            return new UTF8Encoding(false, false).GetString(bytes);
        }
    }

    // Mailers label text with an older or narrower charset than the bytes use: 8-bit text as us-ascii, GBK as
    // gb2312, Windows code page 949 as euc-kr, or UTF-8 under a legacy label. When the declared charset rejects the
    // bytes, try its superset and then UTF-8 before replacing anything, and report what was done.
    private static string DecodeDeclared(byte[] bytes, string normalized, IList<EmailDiagnostic> diagnostics, string location) {
        Encoding strict = ResolveStrictEncoding(normalized);
        try {
            return strict.GetString(bytes);
        } catch (DecoderFallbackException) {
        }
        foreach (string candidate in GetFallbackCharsets(normalized)) {
            try {
                string value = ResolveStrictEncoding(candidate).GetString(bytes);
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_CHARSET_MISMATCH",
                    string.Concat("The text was not valid ", normalized, "; it was decoded as ", candidate, "."),
                    OfficeDiagnosticSeverity.Warning, location));
                return value;
            } catch (Exception exception) when (exception is DecoderFallbackException
                                                || exception is ArgumentException
                                                || exception is NotSupportedException) {
            }
        }
        diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_CHARSET_INVALID_BYTES",
            string.Concat("The text contains bytes that are invalid in ", normalized, "; they were replaced with U+FFFD."),
            OfficeDiagnosticSeverity.Warning, location));
        Encoding lenient = (Encoding)strict.Clone();
        lenient.DecoderFallback = new DecoderReplacementFallback("\uFFFD");
        return lenient.GetString(bytes);
    }

    private static IEnumerable<string> GetFallbackCharsets(string normalized) {
        switch (normalized) {
            case "gb2312":
            case "gbk":
                yield return "gb18030";
                break;
            case "euc-kr":
                yield return "ks_c_5601-1987";
                break;
        }
        if (normalized != "utf-8" && normalized != "utf8") yield return "utf-8";
        if (normalized == "us-ascii" || normalized == "ascii") yield return "windows-1252";
    }

    /// <summary>Maps charset labels that mailers use but .NET does not recognise to their registered names.</summary>
    internal static string NormalizeCharset(string charset) {
        string normalized = charset.Trim().Trim('"').ToLowerInvariant();
        return normalized switch {
            "shift-jis" or "sjis" or "x-sjis" or "ms_kanji" or "cp932" or "windows-31j" => "shift_jis",
            "x-gbk" or "cp936" => "gbk",
            "cp949" or "ks_c_5601" => "ks_c_5601-1987",
            "x-euc-jp" => "euc-jp",
            "utf8" => "utf-8",
            _ when normalized.StartsWith("cp125", StringComparison.Ordinal) && normalized.Length == 6 => "windows-" + normalized.Substring(2),
            _ => normalized
        };
    }

    internal static bool TryDecodeTextStrict(byte[] bytes, string? charset, out string value) {
        value = string.Empty;
        try {
            value = ResolveStrictEncoding(charset).GetString(bytes);
            return true;
        } catch (Exception exception) when (exception is ArgumentException
                                            || exception is NotSupportedException
                                            || exception is DecoderFallbackException) {
            return false;
        }
    }

    internal static byte[] EncodeText(string text, string? charset) {
        ArgumentNullException.ThrowIfNull(text);
        return ResolveStrictEncoding(charset).GetBytes(text);
    }

    internal static Encoding ResolveStrictEncoding(string? charset) {
        string normalized = string.IsNullOrWhiteSpace(charset)
            ? "utf-8"
            : NormalizeCharset(charset!);
        Encoding encoding;
        switch (normalized) {
            case "us-ascii":
            case "ascii":
                encoding = OfficeCodePages.GetEncoding(Encoding.ASCII.CodePage,
                    EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                break;
            case "utf-8":
            case "utf8":
                encoding = new UTF8Encoding(false, true);
                break;
            case "utf-16":
            case "unicode":
                encoding = new UnicodeEncoding(false, false, true);
                break;
            case "utf-16be":
                encoding = new UnicodeEncoding(true, false, true);
                break;
            case "iso-8859-1":
            case "latin1":
            case "latin-1":
                encoding = OfficeCodePages.GetEncoding(28591,
                    EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                break;
            case "windows-1252":
            case "cp1252":
                encoding = OfficeCodePages.GetEncoding(1252,
                    EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                break;
            default:
                encoding = OfficeCodePages.GetEncoding(normalized,
                    EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                break;
        }
        return encoding;
    }

    internal static string DecodeText(byte[] bytes, int codePage, IList<EmailDiagnostic> diagnostics,
        string location) {
        try {
            return OfficeCodePages.GetEncoding(codePage).GetString(bytes);
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_CHARSET_UNSUPPORTED",
                string.Concat("Code page ", codePage.ToString(CultureInfo.InvariantCulture),
                    " is unavailable; UTF-8 fallback was used."),
                OfficeDiagnosticSeverity.Warning, location));
            return new UTF8Encoding(false, false).GetString(bytes);
        }
    }

    internal static byte[] DecodeTransfer(byte[] bytes, string? transferEncoding, IList<EmailDiagnostic> diagnostics, string location) {
        long decodedLength = GetDecodedLength(bytes, 0, bytes.Length, transferEncoding);
        return DecodeTransfer(bytes, 0, bytes.Length, decodedLength, transferEncoding, diagnostics, location);
    }

    internal static bool IsSupportedTransferEncoding(string? transferEncoding) {
        string normalized = (transferEncoding ?? string.Empty).Trim().ToLowerInvariant();
        return normalized == ""
            || normalized == "7bit"
            || normalized == "8bit"
            || normalized == "binary"
            || normalized == "base64"
            || normalized == "quoted-printable";
    }

    internal static byte[] DecodeTransfer(byte[] bytes, int offset, int count, long decodedLength,
        string? transferEncoding, IList<EmailDiagnostic> diagnostics, string location,
        OfficeBase64.MimeAnalysis? base64Analysis = null) {
        string normalized = (transferEncoding ?? string.Empty).Trim().ToLowerInvariant();
        switch (normalized) {
            case "base64":
                return DecodeBase64(bytes, offset, count, decodedLength, diagnostics, location, base64Analysis);
            case "quoted-printable":
                return DecodeQuotedPrintable(bytes, offset, count, checked((int)decodedLength), false, diagnostics, location);
            case "7bit":
            case "8bit":
            case "binary":
            case "":
                return Copy(bytes, offset, count);
            default:
                if (MimeUuencodeCodec.IsEncoding(normalized) &&
                    MimeUuencodeCodec.TryMeasure(bytes, offset, count, out long uuencodedLength)) {
                    return MimeUuencodeCodec.Decode(bytes, offset, count, uuencodedLength);
                }
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN",
                    string.Concat("Transfer encoding '", normalized, "' was preserved without decoding."),
                    OfficeDiagnosticSeverity.Warning, location));
                return Copy(bytes, offset, count);
        }
    }

    internal static long GetDecodedLength(byte[] bytes, int offset, int count, string? transferEncoding,
        IList<EmailDiagnostic>? diagnostics = null, string? location = null) =>
        GetDecodedLength(bytes, offset, count, transferEncoding, out _, diagnostics, location);

    internal static long GetDecodedLength(byte[] bytes, int offset, int count, string? transferEncoding,
        out OfficeBase64.MimeAnalysis? base64Analysis,
        IList<EmailDiagnostic>? diagnostics = null, string? location = null) {
        base64Analysis = null;
        string normalized = (transferEncoding ?? string.Empty).Trim().ToLowerInvariant();
        switch (normalized) {
            case "base64":
                var analysis = new OfficeBase64.MimeAnalysis();
                analysis.Append(bytes, offset, count);
                base64Analysis = analysis;
                long base64Length = OfficeBase64.GetMimeDecodedLength(bytes, offset, count,
                    out _, out _, analysis);
                if (diagnostics != null && !analysis.IsValid) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_INVALID",
                        "The invalid Base64 payload was preserved without decoding.",
                        OfficeDiagnosticSeverity.Error, location));
                } else if (diagnostics != null && analysis.RecoveredPadding) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_PADDING_RECOVERED",
                        "Missing Base64 padding was recovered.", OfficeDiagnosticSeverity.Warning, location));
                }
                return base64Length;
            case "quoted-printable":
                long quotedLength = GetQuotedPrintableDecodedLength(bytes, offset, count, out bool invalidQuoted);
                if (diagnostics != null && invalidQuoted) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_QUOTED_PRINTABLE_INVALID",
                        "An invalid quoted-printable escape was preserved.",
                        OfficeDiagnosticSeverity.Warning, location));
                }
                return quotedLength;
            case "7bit":
            case "8bit":
            case "binary":
            case "":
                return count;
            default:
                if (MimeUuencodeCodec.IsEncoding(normalized) &&
                    MimeUuencodeCodec.TryMeasure(bytes, offset, count, out long uuencodedLength)) return uuencodedLength;
                diagnostics?.Add(new EmailDiagnostic("EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN",
                    string.Concat("Transfer encoding '", normalized, "' was preserved without decoding."),
                    OfficeDiagnosticSeverity.Warning, location));
                return count;
        }
    }

    /// <summary>
    /// Returns the decoded length of a MIME part and shortens <paramref name="count"/> to the encoded payload when
    /// readable text follows a complete base64 payload.
    /// </summary>
    internal static long GetPayloadDecodedLength(byte[] bytes, int offset, ref int count, string? transferEncoding,
        out OfficeBase64.MimeAnalysis? base64Analysis, IList<EmailDiagnostic> diagnostics, string location, bool reportInvalid) {
        var problems = new List<EmailDiagnostic>();
        long length = GetDecodedLength(bytes, offset, count, transferEncoding, out base64Analysis,
            reportInvalid ? problems : null, location);
        if (base64Analysis is { IsValid: false } &&
            MimeBase64Payload.TryFindTrailingText(bytes, offset, count, out int payloadCount)) {
            problems.Clear();
            problems.Add(CreateBase64TrailingTextDiagnostic(count - payloadCount, location));
            count = payloadCount;
            length = GetDecodedLength(bytes, offset, count, transferEncoding, out base64Analysis);
        }
        foreach (EmailDiagnostic problem in problems) diagnostics.Add(problem);
        return length;
    }

    internal static EmailDiagnostic CreateBase64TrailingTextDiagnostic(long byteCount, string location) =>
        new EmailDiagnostic(Base64TrailingTextDiagnosticCode,
            string.Concat("The Base64 payload is followed by ", byteCount.ToString(CultureInfo.InvariantCulture),
                " bytes of plain text. They were kept in a message body and left out of an attachment."),
            OfficeDiagnosticSeverity.Warning, location);

    private static long GetQuotedPrintableDecodedLength(byte[] bytes, int offset, int count, out bool invalid) {
        long length = count;
        int end = checked(offset + count);
        invalid = false;
        for (int index = offset; index < end; index++) {
            index = Array.IndexOf(bytes, (byte)'=', index, end - index);
            if (index < 0) break;
            if (index + 1 < end && bytes[index + 1] == '\n') {
                length -= 2;
                index++;
            } else if (index + 2 < end && bytes[index + 1] == '\r' && bytes[index + 2] == '\n') {
                length -= 3;
                index += 2;
            } else if (index + 2 < end && TryHex(bytes[index + 1], out _) && TryHex(bytes[index + 2], out _)) {
                length -= 2;
                index += 2;
            } else {
                invalid = true;
            }
        }
        return length;
    }

    internal static byte[] DecodeBase64(string value, IList<EmailDiagnostic> diagnostics, string location) {
        string compact = RemoveWhiteSpace(value);
        if (compact.Length == 0) return Array.Empty<byte>();
        try {
            return OfficeBase64.FromBase64String(compact);
        } catch (FormatException) {
            int remainder = compact.Length % 4;
            if (remainder != 0) compact = compact.PadRight(compact.Length + (4 - remainder), '=');
            try {
                byte[] recovered = OfficeBase64.FromBase64String(compact);
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_PADDING_RECOVERED",
                    "Missing Base64 padding was recovered.", OfficeDiagnosticSeverity.Warning, location));
                return recovered;
            } catch (FormatException ex) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_INVALID", ex.Message,
                    OfficeDiagnosticSeverity.Error, location));
                return Encoding.ASCII.GetBytes(value);
            }
        }
    }

    private static byte[] DecodeBase64(byte[] input, int offset, int count, long decodedLength,
        IList<EmailDiagnostic> diagnostics, string location, OfficeBase64.MimeAnalysis? analysis) {
        if (decodedLength == 0) return Array.Empty<byte>();
        byte[] output = new byte[checked((int)decodedLength)];
        bool decoded = OfficeBase64.TryDecodeMime(input, offset, count, output,
            out int written, out bool recoveredPadding, analysis);
#if NET8_0_OR_GREATER
        bool reportRecovery = decoded && written == output.Length && recoveredPadding;
#else
        // Legacy decoding reports a recovered partial quartet even when the final length is invalid.
        bool reportRecovery = recoveredPadding;
#endif
        if (reportRecovery) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_PADDING_RECOVERED",
                "Missing Base64 padding was recovered.", OfficeDiagnosticSeverity.Warning, location));
        }
        if (decoded && written == output.Length) return output;
        diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_BASE64_INVALID",
            "The invalid Base64 payload was preserved without decoding.",
            OfficeDiagnosticSeverity.Error, location));
        if (output.Length != count) output = new byte[count];
        Buffer.BlockCopy(input, offset, output, 0, count);
        return output;
    }

    internal static byte[] DecodeQuotedPrintable(byte[] input, bool headerMode,
        IList<EmailDiagnostic> diagnostics, string location) =>
        DecodeQuotedPrintable(input, 0, input.Length,
            checked((int)GetQuotedPrintableDecodedLength(input, 0, input.Length, out _)),
            headerMode, diagnostics, location);

    private static byte[] DecodeQuotedPrintable(byte[] input, int offset, int count, int decodedLength,
        bool headerMode, IList<EmailDiagnostic> diagnostics, string location) {
        var output = new byte[decodedLength];
        int written = 0;
        int end = checked(offset + count);
        while (offset < end) {
            int equals = Array.IndexOf(input, (byte)'=', offset, end - offset);
            if (equals < 0) equals = end;
            int run = equals - offset;
            Buffer.BlockCopy(input, offset, output, written, run);
            written += run;
            offset = equals;
            if (offset == end) break;
            if (offset + 1 < end && input[offset + 1] == '\n') {
                offset += 2;
            } else if (offset + 2 < end && input[offset + 1] == '\r' && input[offset + 2] == '\n') {
                offset += 3;
            } else if (offset + 2 < end && TryHex(input[offset + 1], out int high) && TryHex(input[offset + 2], out int low)) {
                output[written++] = (byte)(high << 4 | low);
                offset += 3;
            } else {
                output[written++] = input[offset++];
                if (!headerMode) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_QUOTED_PRINTABLE_INVALID",
                        "An invalid quoted-printable escape was preserved.", OfficeDiagnosticSeverity.Warning, location));
                }
            }
        }
        return output;
    }

    private static string RemoveWhiteSpace(string value) {
        StringBuilder builder = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++) {
            if (!char.IsWhiteSpace(value[i])) builder.Append(value[i]);
        }
        return builder.ToString();
    }

    private static byte[] Copy(byte[] input, int offset, int count) {
        if (offset == 0 && count == input.Length) return input;
        byte[] result = new byte[count];
        Buffer.BlockCopy(input, offset, result, 0, count);
        return result;
    }

    private static bool TryHex(byte value, out int result) {
        if (value >= '0' && value <= '9') {
            result = value - '0';
            return true;
        }
        if (value >= 'A' && value <= 'F') {
            result = value - 'A' + 10;
            return true;
        }
        if (value >= 'a' && value <= 'f') {
            result = value - 'a' + 10;
            return true;
        }
        result = 0;
        return false;
    }

    private static string DecodeLatin1(byte[] bytes) {
        char[] characters = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) characters[i] = (char)bytes[i];
        return new string(characters);
    }

    private static string DecodeWindows1252(byte[] bytes) {
        const string replacements = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F" +
            "\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";
        char[] characters = new char[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) {
            byte value = bytes[i];
            characters[i] = value >= 0x80 && value <= 0x9F ? replacements[value - 0x80] : (char)value;
        }
        return new string(characters);
    }
}
