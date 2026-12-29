using System.Buffers.Binary;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>
    /// Recognizes formats whose kind alone does not name their handler: archives other than ZIP, images, Outlook data
    /// files, dBASE tables and WordPerfect documents. The candidate carries the extension that owns the format.
    /// </summary>
    private static DetectionCandidate? MatchSignature(ReadOnlySpan<byte> prefix) =>
        MatchArchiveSignature(prefix) ?? MatchImageSignature(prefix) ?? MatchDataFileSignature(prefix);

    private static DetectionCandidate? MatchArchiveSignature(ReadOnlySpan<byte> prefix) {
        // A TAR stores its first member's content after a 512-byte header, so it is recognized before any signature
        // that is searched for beyond the first bytes, and before magic that a member name could begin with.
        if (IsTarHeader(prefix)) return Archive(".tar", "application/x-tar");
        if (prefix.StartsWith(new byte[] { 0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C })) return Archive(".7z", "application/x-7z-compressed");
        if (prefix.StartsWith("Rar!\x1A\x07"u8)) return Archive(".rar", "application/vnd.rar");
        if (prefix.StartsWith(new byte[] { 0x1F, 0x8B, 0x08 })) return Archive(".gz", "application/gzip");
        if (prefix.Length >= 10 && prefix.StartsWith("BZh"u8) && prefix[3] is >= (byte)'1' and <= (byte)'9' &&
            (prefix.Slice(4, 6).SequenceEqual(new byte[] { 0x31, 0x41, 0x59, 0x26, 0x53, 0x59 }) ||
             prefix.Slice(4, 6).SequenceEqual(new byte[] { 0x17, 0x72, 0x45, 0x38, 0x50, 0x90 }))) {
            return Archive(".bz2", "application/x-bzip2");
        }
        if (prefix.StartsWith(new byte[] { 0xFD, 0x37, 0x7A, 0x58, 0x5A, 0x00 })) return Archive(".xz", "application/x-xz");
        if (prefix.StartsWith(new byte[] { 0x28, 0xB5, 0x2F, 0xFD })) return Archive(".zst", "application/zstd");
        if (prefix.StartsWith(new byte[] { 0x04, 0x22, 0x4D, 0x18 })) return Archive(".lz4", "application/x-lz4");
        if (prefix.StartsWith("LZIP\x01"u8)) return Archive(".lz", "application/x-lzip");
        if (prefix.Length >= 3 && prefix[0] == 0x1F && prefix[1] == 0x9D && (prefix[2] & 0x60) == 0 && (prefix[2] & 0x1F) is >= 9 and <= 16) {
            return Archive(".z", "application/x-compress");
        }
        if (prefix.StartsWith("!<arch>\n"u8)) return Archive(".ar", "application/x-archive");
        if (prefix.StartsWith(new byte[] { 0xED, 0xAB, 0xEE, 0xDB })) return Archive(".rpm", "application/x-rpm");
        if (prefix.StartsWith("xar!\0"u8)) return Archive(".xar", "application/x-xar");
        if (prefix.StartsWith("MSWIM\0\0\0"u8)) return Archive(".wim", "application/x-ms-wim");
        if (IsTextCpioHeader(prefix)) return Archive(".cpio", "application/x-cpio");
        const int isoIdentifier = 16 * 2048 + 1;
        if (prefix.Length >= isoIdentifier + 5 && prefix.Slice(isoIdentifier, 5).SequenceEqual("CD001"u8)) {
            return Archive(".iso", "application/x-iso9660-image");
        }
        return null;

        static DetectionCandidate Archive(string extension, string mediaType) =>
            DetectionCandidate.Signature(ReaderInputKind.Zip, extension, mediaType);
    }

    private static DetectionCandidate? MatchImageSignature(ReadOnlySpan<byte> prefix) {
        if (prefix.StartsWith(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A })) return Image(".png", "image/png");
        if (prefix.StartsWith(new byte[] { 0xFF, 0xD8, 0xFF })) return Image(".jpg", "image/jpeg");
        if (prefix.StartsWith("GIF87a"u8) || prefix.StartsWith("GIF89a"u8)) return Image(".gif", "image/gif");
        if (prefix.StartsWith("II*\0"u8) || prefix.StartsWith("MM\0*"u8) ||
            prefix.StartsWith("II+\0"u8) || prefix.StartsWith("MM\0+"u8)) return Image(".tif", "image/tiff");
        if (prefix.Length >= 12 && prefix.StartsWith("RIFF"u8) && prefix.Slice(8, 4).SequenceEqual("WEBP"u8)) return Image(".webp", "image/webp");
        // "BM" is ordinary text, so the reserved field and a known header size have to agree.
        if (prefix.Length >= 18 && prefix.StartsWith("BM"u8) && BinaryPrimitives.ReadUInt32LittleEndian(prefix.Slice(6, 4)) == 0 &&
            BinaryPrimitives.ReadUInt32LittleEndian(prefix.Slice(14, 4)) is 12 or 40 or 52 or 56 or 64 or 108 or 124) {
            return Image(".bmp", "image/bmp");
        }
        if (prefix.Length >= 44 && prefix.StartsWith(new byte[] { 1, 0, 0, 0 }) && prefix.Slice(40, 4).SequenceEqual(" EMF"u8)) {
            return Image(".emf", "image/emf");
        }
        if (prefix.StartsWith(new byte[] { 0xD7, 0xCD, 0xC6, 0x9A }) || prefix.StartsWith(new byte[] { 1, 0, 9, 0, 0, 3 })) {
            return Image(".wmf", "image/wmf");
        }
        if (IsIconDirectory(prefix)) return Image(".ico", "image/x-icon");
        if (prefix.Length >= 128 && prefix[0] == 0x0A && prefix[1] <= 5 && prefix[1] != 1 && prefix[2] == 1 &&
            prefix[3] is 1 or 2 or 4 or 8 && prefix[64] == 0 && prefix[65] is >= 1 and <= 4) {
            return Image(".pcx", "image/x-pcx");
        }
        if (prefix.Length >= 12 && prefix.Slice(4, 4).SequenceEqual("ftyp"u8)) {
            ReadOnlySpan<byte> brand = prefix.Slice(8, 4);
            if (brand.SequenceEqual("avif"u8) || brand.SequenceEqual("avis"u8)) return Image(".avif", "image/avif");
            if (brand.SequenceEqual("heic"u8) || brand.SequenceEqual("heix"u8) || brand.SequenceEqual("hevc"u8) ||
                brand.SequenceEqual("mif1"u8) || brand.SequenceEqual("msf1"u8)) return Image(".heic", "image/heic");
        }
        if (prefix.StartsWith(new byte[] { 0, 0, 0, 0x0C, 0x6A, 0x50, 0x20, 0x20, 0x0D, 0x0A, 0x87, 0x0A }) ||
            prefix.StartsWith(new byte[] { 0xFF, 0x4F, 0xFF, 0x51 })) return Image(".jp2", "image/jp2");
        return null;

        static DetectionCandidate Image(string extension, string mediaType) =>
            DetectionCandidate.Signature(ReaderInputKind.Unknown, extension, mediaType);
    }

    private static DetectionCandidate? MatchDataFileSignature(ReadOnlySpan<byte> prefix) {
        // The client magic "SM" follows the header magic in PST and OST files; address books use another one.
        if (prefix.Length >= 10 && prefix.StartsWith("!BDN"u8) && prefix[8] == (byte)'S' && prefix[9] == (byte)'M') {
            return DetectionCandidate.Signature(ReaderInputKind.Email, ".pst", "application/vnd.ms-outlook-pst");
        }
        if (prefix.Length >= 10 && prefix.StartsWith(new byte[] { 0xFF, 0x57, 0x50, 0x43 }) && prefix[8] == 1 && prefix[9] == 0x0A) {
            return DetectionCandidate.Signature(ReaderInputKind.Word, ".wpd", "application/vnd.wordperfect");
        }
        return IsDbfHeader(prefix) ? DetectionCandidate.Signature(ReaderInputKind.Dbf, ".dbf", "application/vnd.dbf") : null;
    }

    /// <summary>Checks the header checksum, which also identifies archives written before the ustar magic existed.</summary>
    private static bool IsTarHeader(ReadOnlySpan<byte> prefix) {
        if (prefix.Length < 512 || prefix[0] == 0) return false;
        const int checksumOffset = 148;
        int index = checksumOffset;
        int end = checksumOffset + 8;
        while (index < end && prefix[index] == ' ') index++;
        int expected = 0;
        int digits = 0;
        for (; index < end && prefix[index] is >= (byte)'0' and <= (byte)'7'; index++, digits++) expected = expected * 8 + (prefix[index] - '0');
        if (digits == 0 || index < end && prefix[index] != 0 && prefix[index] != ' ') return false;
        int unsignedSum = 0;
        int signedSum = 0;
        for (int position = 0; position < 512; position++) {
            byte value = position >= checksumOffset && position < end ? (byte)' ' : prefix[position];
            unsignedSum += value;
            signedSum += (sbyte)value;
        }
        return expected == unsignedSum || expected == signedSum;
    }

    private static bool IsTextCpioHeader(ReadOnlySpan<byte> prefix) {
        bool portable = prefix.StartsWith("070707"u8);
        if (!portable && !prefix.StartsWith("070701"u8) && !prefix.StartsWith("070702"u8)) return false;
        int length = portable ? 76 : 110;
        if (prefix.Length < length) return false;
        foreach (byte value in prefix.Slice(6, length - 6)) {
            bool digit = portable
                ? value is >= (byte)'0' and <= (byte)'7'
                : value is >= (byte)'0' and <= (byte)'9' or >= (byte)'a' and <= (byte)'f' or >= (byte)'A' and <= (byte)'F';
            if (!digit) return false;
        }
        return true;
    }

    private static bool IsIconDirectory(ReadOnlySpan<byte> prefix) {
        if (prefix.Length < 22 || !prefix.StartsWith(new byte[] { 0, 0, 1, 0 })) return false;
        int count = BinaryPrimitives.ReadUInt16LittleEndian(prefix.Slice(4, 2));
        return count is > 0 and <= 256 && prefix[9] == 0 &&
               BinaryPrimitives.ReadUInt32LittleEndian(prefix.Slice(14, 4)) > 0 &&
               BinaryPrimitives.ReadUInt32LittleEndian(prefix.Slice(18, 4)) >= 6 + 16 * count;
    }

    /// <summary>dBASE has no magic number, so the version, date, sizes, first field and header end must all agree.</summary>
    private static bool IsDbfHeader(ReadOnlySpan<byte> prefix) {
        if (prefix.Length < 65 || prefix[0] is not (0x02 or 0x03 or 0x30 or 0x31 or 0x32 or 0x43 or 0x63 or 0x83 or 0x8B or 0xCB or 0xF5 or 0xFB)) return false;
        if (prefix[2] is < 1 or > 12 || prefix[3] is < 1 or > 31) return false;
        int headerLength = BinaryPrimitives.ReadUInt16LittleEndian(prefix.Slice(8, 2));
        int recordLength = BinaryPrimitives.ReadUInt16LittleEndian(prefix.Slice(10, 2));
        if (headerLength < 65 || recordLength < 2 || !IsAsciiLetter(prefix[32]) || !IsAsciiLetter(prefix[43])) return false;
        // A field name ends with a zero byte, which text does not contain.
        if (prefix.Slice(33, 10).IndexOf((byte)0) < 0) return false;
        for (int offset = 32; offset < headerLength && offset < prefix.Length; offset += 32) {
            if (prefix[offset] == 0x0D) return offset > 32;
        }
        return prefix.Length < headerLength;

        static bool IsAsciiLetter(byte value) => value is >= (byte)'A' and <= (byte)'Z' or >= (byte)'a' and <= (byte)'z';
    }

    /// <summary>An mbox opens with "From sender date"; the time tells that line from prose, and headers follow it.</summary>
    private static bool LooksLikeMailbox(string text) {
        if (!text.StartsWith("From ", StringComparison.Ordinal)) return false;
        int lineEnd = text.IndexOf('\n');
        if (lineEnd < 0) return false;
        bool hasTime = false;
        for (int index = 6; index + 2 < lineEnd && !hasTime; index++) {
            hasTime = text[index] == ':' && char.IsDigit(text[index - 1]) && char.IsDigit(text[index + 1]) && char.IsDigit(text[index + 2]);
        }
        return hasTime && LooksLikeEmailMessage(text);
    }

    /// <summary>
    /// Tokenizes the inspected text, so a log line such as "[2026-01-31 10:00] started" or a "[1] reference" is not
    /// taken for JSON. A prefix that ends inside the document counts as JSON, and so do JSON Lines records.
    /// </summary>
    private static bool LooksLikeJson(string text, bool cutOff) {
        if (text.Length < 2 || (text[0] != '{' && text[0] != '[')) return false;
        byte[] bytes = Encoding.UTF8.GetBytes(text);
        var reader = new Utf8JsonReader(bytes, isFinalBlock: false, new JsonReaderState(new JsonReaderOptions {
            AllowTrailingCommas = true,
            CommentHandling = JsonCommentHandling.Skip,
            MaxDepth = int.MaxValue
        }));
        int tokens = 0;
        try {
            while (reader.Read()) {
                tokens++;
                if (reader.CurrentDepth == 0 && reader.TokenType is JsonTokenType.EndObject or JsonTokenType.EndArray) {
                    return IsEndOrNextJsonLine(bytes, (int)reader.BytesConsumed);
                }
            }
        } catch (JsonException) {
            return false;
        }
        // One bracket followed by nothing that can be tokenized is not evidence of JSON, unless a value was cut off there.
        return tokens > 1 || tokens == 1 && (IsUnfinishedString(bytes, (int)reader.BytesConsumed) ||
            cutOff && text[0] == '[' && IsUnfinishedScalar(text.Substring(1).TrimStart()));
    }

    /// <summary>Whether the text is the beginning of a number or of true, false or null.</summary>
    private static bool IsUnfinishedScalar(string text) {
        if (text.Length == 0) return false;
        foreach (string literal in new[] { "true", "false", "null" }) {
            if (literal.StartsWith(text, StringComparison.Ordinal)) return true;
        }
        foreach (char value in text) {
            if (value is not (>= '0' and <= '9' or '-' or '+' or '.' or 'e' or 'E')) return false;
        }
        return char.IsDigit(text[0]) || text[0] == '-';
    }

    /// <summary>Whether a string opens here and runs to the end. JSON strings cannot contain a line break.</summary>
    private static bool IsUnfinishedString(byte[] bytes, int position) {
        while (position < bytes.Length && bytes[position] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') position++;
        return position < bytes.Length && bytes[position] == (byte)'"' && Array.IndexOf(bytes, (byte)'\n', position) < 0;
    }

    private static bool IsEndOrNextJsonLine(byte[] bytes, int position) {
        bool newLine = false;
        for (; position < bytes.Length; position++) {
            byte value = bytes[position];
            if (value is (byte)'\n' or (byte)'\r') newLine = true;
            else if (value == (byte)'/' && position + 1 < bytes.Length && bytes[position + 1] is (byte)'/' or (byte)'*') return true;
            else if (value is not ((byte)' ' or (byte)'\t')) return newLine && (value is (byte)'{' or (byte)'[' || IsJsonScalarLine(bytes, position));
        }
        return true;
    }

    /// <summary>Whether the line holds one complete string, number or literal, which is a valid JSON Lines record.</summary>
    private static bool IsJsonScalarLine(byte[] bytes, int position) {
        int end = Array.IndexOf(bytes, (byte)'\n', position);
        var reader = new Utf8JsonReader(new ReadOnlySpan<byte>(bytes, position, (end < 0 ? bytes.Length : end) - position), isFinalBlock: true, state: default);
        try {
            return reader.Read() && !reader.Read();
        } catch (JsonException) {
            return false;
        }
    }

    /// <summary>Tells a root element from prose in angle brackets: anything after its name has to be an attribute.</summary>
    private static bool LooksLikeXmlRoot(string text, string rootName, string rootTag, bool cutOff) {
        if (text.StartsWith("<!", StringComparison.Ordinal) || text.StartsWith("<?", StringComparison.Ordinal)) return true;
        if (rootName.Length == 0) return cutOff && IsUnfinishedOpeningTag(text);
        if (!char.IsLetter(rootName[0]) && rootName[0] != '_') return false;
        string attributes = rootTag.Substring(1 + rootName.Length).TrimEnd('>').TrimEnd('/').Trim();
        return attributes.Length == 0 || attributes.IndexOf('=') > 0;
    }

    /// <summary>Whether an element name and quoted attributes run to the end of a text that was cut off there.</summary>
    private static bool IsUnfinishedOpeningTag(string text) {
        int position = 1;
        if (!SkipName()) return false;
        while (true) {
            int nameEnd = position;
            SkipWhitespace();
            if (position == text.Length) return true;
            if (text[position] == '/') return position + 1 == text.Length;
            if (position == nameEnd || !SkipName()) return false;
            SkipWhitespace();
            if (position == text.Length) return true;
            if (text[position++] != '=') return false;
            SkipWhitespace();
            if (position == text.Length) return true;
            char quote = text[position++];
            if (quote is not ('"' or '\'')) return false;
            int end = text.IndexOf(quote, position);
            int length = (end < 0 ? text.Length : end) - position;
            if (text.IndexOf('<', position, length) >= 0) return false;
            if (end < 0) return true;
            position = end + 1;
        }

        void SkipWhitespace() {
            while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
        }

        bool SkipName() {
            if (position == text.Length || !char.IsLetter(text[position]) && text[position] != '_') return false;
            while (position < text.Length && (char.IsLetterOrDigit(text[position]) || text[position] is '_' or '-' or '.' or ':')) position++;
            return true;
        }
    }
}
