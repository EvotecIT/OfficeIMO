namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    // A picture that the Markdown leaves out must not make the search read the whole document.
    private const int MaximumSkippedPictures = 64;

    /// <summary>
    /// Leaves only the media type and a checksum of pictures with much data in their address. The data is no text, would fill many
    /// chunks, and is in the assets of the document. A picture that is not there keeps its data. The checksum tells one picture
    /// from another.
    /// </summary>
    private static string ShortenPictureData(string markdown, IReadOnlyList<OfficeDocumentAsset> assets) {
        const string scheme = "data:";
        if (markdown.IndexOf(scheme, StringComparison.OrdinalIgnoreCase) < 0) return markdown;
        StringBuilder? result = null;
        HashSet<string>? kept = null;
        int copied = 0;
        foreach ((int address, int end) in ReaderMarkdownSyntax.FindPictures(markdown, new List<int>())) {
            bool enclosed = address < end && markdown[address] == '<';
            int start = enclosed ? address + 1 : address;
            if (start < copied || string.Compare(markdown, start, scheme, 0, scheme.Length, StringComparison.OrdinalIgnoreCase) != 0) continue;
            int dataEnd = start;
            while (dataEnd < end && (enclosed ? markdown[dataEnd] != '>' : markdown[dataEnd] is not (' ' or ')' or '\n' or '\r'))) dataEnd++;
            int type = markdown.IndexOfAny(DataTypeEnds, start, dataEnd - start);
            if (type < 0 || dataEnd - type < MaximumPictureDataInText) continue;
            string checksum = Checksum(markdown, type, dataEnd);
            kept ??= new HashSet<string>(assets.Where(static asset => asset.PayloadBytes != null).SelectMany(static asset => new[] {
                Checksum(Convert.ToBase64String(asset.PayloadBytes!).TrimEnd('=')), ChecksumOfText(Encoding.UTF8.GetString(asset.PayloadBytes!))
            }), StringComparer.Ordinal);
            int text = markdown.IndexOf(',', type, dataEnd - type) + 1;
            if (!kept.Contains(checksum.Length > 0 || text == 0 ? checksum : ChecksumOfText(Uri.UnescapeDataString(markdown.Substring(text, dataEnd - text))))) continue;
            (result ??= new StringBuilder(markdown.Length)).Append(markdown, copied, type - copied).Append(checksum);
            copied = dataEnd;
        }
        return result == null ? markdown : result.Append(markdown, copied, markdown.Length - copied).ToString();
    }

    /// <summary>A checksum of the Base64 data of an address, or nothing for other data, which is not compared either.</summary>
    private static string Checksum(string text, int start, int end) {
        const string encoding = ";base64,";
        int data = text.IndexOf(encoding, start, end - start, StringComparison.OrdinalIgnoreCase);
        return data < 0 ? string.Empty : Checksum(ReadBase64(text, data + encoding.Length, end).TakeWhile(static character => character != '='));
    }

    /// <summary>A checksum of the letters and digits of data that is written as text, whose signs can be escaped in several ways.</summary>
    private static string ChecksumOfText(string text) => Checksum(text.Where(static character => character < 128 && char.IsLetterOrDigit(character)));

    private static string Checksum(IEnumerable<char> payload) {
        uint hash = 2166136261;
        foreach (char character in payload) hash = unchecked((hash ^ character) * 16777619);
        return "#" + hash.ToString("x8", CultureInfo.InvariantCulture);
    }

    /// <summary>Reads Base64 data that an address can escape or break over lines.</summary>
    private static IEnumerable<char> ReadBase64(string text, int offset, int end) {
        while (offset < end) {
            char character = text[offset++];
            if (character == '%' && offset + 2 <= end && byte.TryParse(text.Substring(offset, 2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out byte code)) {
                character = (char)code;
                offset += 2;
            }
            if (!char.IsWhiteSpace(character) && character != '\\') yield return character;
        }
    }

    private const int MaximumPictureDataInText = 1024;
    private static readonly char[] DataTypeEnds = { ';', ',' };

    /// <summary>
    /// Finds the chunk that shows each picture and the end of the picture in it. The Markdown names the pictures in document
    /// order. It can be cut anywhere when a line is longer than a chunk, so the chunks are read as one text. A picture that the
    /// Markdown leaves out follows the chunk that holds the text before it.
    /// </summary>
    internal static void PlacePictures(IReadOnlyList<ReaderChunk> chunks, IReadOnlyList<OfficeDocumentAsset> pictures,
        IReadOnlyList<OfficeDocumentBlock> blocks, Func<string, string?>? resolve = null) {
        if (chunks.Count == 0 || pictures.Count == 0) return;
        string text = chunks.Count == 1 ? chunks[0].Text : string.Concat(chunks.Select(static chunk => chunk.Text));
        var parts = new List<int>(chunks.Count);
        int length = 0;
        for (int index = 0; index < chunks.Count; index++) {
            length += chunks[index].Text.Length;
            // A line longer than a chunk goes on in the next one, which then has the same number.
            bool goesOn = index + 1 < chunks.Count && chunks[index].Location.StartLine is int line && chunks[index + 1].Location.StartLine == line;
            if (!goesOn) parts.Add(length);
        }
        List<(int Address, int End)> targets = ReaderMarkdownSyntax.FindPictures(text, parts);
        int next = 0, chunk = 0, start = 0;
        // Text that the Markdown writes differently is not found, which must not cost a search of the document for every picture.
        long searchable = 8L * text.Length;
        foreach (OfficeDocumentAsset picture in pictures) {
            string? source = picture.PayloadBytes != null ? null : resolve == null ? picture.SourceObjectId : resolve(picture.SourceObjectId ?? string.Empty);
            string? payload = null;
            int end = -1;
            for (int index = next; index < Math.Min(targets.Count, next + MaximumSkippedPictures) && end < 0; index++) {
                if (!IsTarget(text, targets[index].Address, source, picture, ref payload)) continue;
                end = targets[index].End;
                next = index + 1;
            }
            if (end < 0) {
                string before = FindTextBefore(blocks, picture.Location.SourceBlockIndex);
                for (int index = chunk, position = start; before.Length > 0 && index < chunks.Count && searchable > 0; position += chunks[index++].Text.Length) {
                    searchable -= chunks[index].Text.Length;
                    if (chunks[index].Text.IndexOf(before, StringComparison.Ordinal) < 0) continue;
                    (chunk, start) = (index, position);
                    break;
                }
                ReaderPicturePlace.SetChunk(picture.Location, chunks[chunk]);
                continue;
            }
            while (chunk < chunks.Count - 1 && end > start + chunks[chunk].Text.Length) start += chunks[chunk++].Text.Length;
            int offset = end - start;
            // The Markdown can add a title before the text.
            string markdown = chunks[chunk].Markdown ?? string.Empty;
            ReaderPicturePlace.SetChunk(picture.Location, chunks[chunk], offset,
                markdown.EndsWith(chunks[chunk].Text, StringComparison.Ordinal) ? markdown.Length - chunks[chunk].Text.Length + offset : -1);
        }
    }

    /// <summary>Returns the start of the last text in or before a block. The index of a block is its place in the list.</summary>
    private static string FindTextBefore(IReadOnlyList<OfficeDocumentBlock> blocks, int? block) {
        for (int index = Math.Min(block ?? -1, blocks.Count - 1); index >= 0; index--) {
            string text = blocks[index].Text;
            if (!string.IsNullOrWhiteSpace(text)) return text.Substring(0, Math.Min(text.Length, 40));
        }
        return string.Empty;
    }

    /// <summary>Whether an address is that of a picture.</summary>
    private static bool IsTarget(string text, int offset, string? source, OfficeDocumentAsset picture, ref string? payload) {
        if (offset < text.Length && text[offset] == '<') offset++;
        if (source == null) {
            // The address leads out of the book.
            if (picture.PayloadBytes == null) return false;
            // The payload was read from the address itself.
            string scheme = "data:" + picture.MediaType;
            return string.Compare(text, offset, scheme, 0, scheme.Length, StringComparison.OrdinalIgnoreCase) == 0
                && IsPayload(text, offset + scheme.Length, payload ??= Convert.ToBase64String(picture.PayloadBytes).TrimEnd('='));
        }
        source = source.Trim();
        return IsAddress(text, offset, source, isEscaped: true) || source.IndexOf('\\') >= 0 && IsAddress(text, offset, source, isEscaped: false);
    }

    /// <summary>Whether the data of an address is that of a picture. Data that is not in Base64 is not compared.</summary>
    private static bool IsPayload(string text, int offset, string payload) {
        const string encoding = ";base64,";
        if (offset < text.Length && text[offset] == '#') {
            string checksum = Checksum(payload);
            return string.CompareOrdinal(text, offset, checksum, 0, checksum.Length) == 0;
        }
        while (offset < text.Length && text[offset] is not (',' or ')' or '>') && string.Compare(text, offset, encoding, 0, encoding.Length, StringComparison.OrdinalIgnoreCase) != 0) offset++;
        if (offset >= text.Length || text[offset] != ';') return true;
        offset += encoding.Length;
        using IEnumerator<char> data = ReadBase64(text, offset, text.Length).GetEnumerator();
        foreach (char character in payload) if (!data.MoveNext() || data.Current != character) return false;
        return true;
    }

    private static bool IsAddress(string text, int offset, string source, bool isEscaped) {
        foreach (char character in source) {
            if (isEscaped && offset < text.Length - 1 && text[offset] == '\\') offset++;
            if (offset >= text.Length) return false;
            if (text[offset] == character) offset++;
            else if (character is ' ' or '(' or ')' && string.CompareOrdinal(text, offset, character == ' ' ? "%20" : character == '(' ? "%28" : "%29", 0, 3) == 0) offset += 3;
            else return false;
        }
        return offset < text.Length && text[offset] is ')' or ' ' or '>';
    }
}
