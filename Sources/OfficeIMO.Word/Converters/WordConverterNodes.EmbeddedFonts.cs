using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>A font program the document carries in its font table, ready to use.</summary>
/// <param name="FamilyName">The family name the font table declares.</param>
/// <param name="Regular">The regular face, or null when the document carries none.</param>
/// <param name="Bold">The bold face, or null.</param>
/// <param name="Italic">The italic face, or null.</param>
/// <param name="BoldItalic">The bold italic face, or null.</param>
internal sealed record WordEmbeddedFontFamily(string FamilyName, byte[]? Regular, byte[]? Bold, byte[]? Italic, byte[]? BoldItalic) {
    /// <summary>The character set the font table declares for the family, as two hexadecimal digits, or null.</summary>
    internal string? CharacterSet { get; init; }
}

internal static partial class WordConverterNodes {
    private const int MaximumEmbeddedFontBytes = 64 * 1024 * 1024;
    // Font table entries can point many families at one large part, so the faces kept in total are bounded too.
    private const long MaximumRetainedEmbeddedFontBytes = 2L * MaximumEmbeddedFontBytes;

    /// <summary>
    /// The font families embedded in the document's font table (<c>w:embedRegular</c>, <c>w:embedBold</c>,
    /// <c>w:embedItalic</c>, <c>w:embedBoldItalic</c>), with obfuscated programs restored.
    /// </summary>
    /// <remarks>
    /// An obfuscated font has its first 32 bytes XORed with the bytes of its <c>w:fontKey</c> GUID, taken in reverse order
    /// of the GUID's hexadecimal digits. Faces that cannot be read or do not start with a TrueType or OpenType signature
    /// are skipped. Entries that refer to the same part with the same key share one restored program. Families are read
    /// lazily, one per step, so the caller decides how many it takes; a face that would take the retained programs past
    /// <see cref="MaximumRetainedEmbeddedFontBytes"/> is skipped.
    /// </remarks>
    /// <param name="document">The document whose font table is read.</param>
    /// <param name="accept">Decides from the declared family name whether its faces are read at all; null reads every family.</param>
    internal static IEnumerable<WordEmbeddedFontFamily> EmbeddedFontFamilies(this WordDocument? document,
        Func<string, bool>? accept = null) {
        if (OwnedModelOf(document) == null) yield break;
        WordPartView? fontTable = WordPackageView.For(document!).Main?.FirstPart(WordPackageView.FontTableRelationshipType);
        OfficeXmlNode root = fontTable?.RootNamed(WordXml.W, "fonts") ?? default;
        if (fontTable == null || root.IsNone) yield break;
        var faces = new EmbeddedFaceReader(fontTable);
        foreach (OfficeXmlNode font in root.WElements("font")) {
            string? name = font.WAttr("name")?.Trim();
            if (string.IsNullOrEmpty(name) || accept?.Invoke(name!) == false) continue;
            byte[]? regular = faces.Read(font.WChild("embedRegular"));
            byte[]? bold = faces.Read(font.WChild("embedBold"));
            byte[]? italic = faces.Read(font.WChild("embedItalic"));
            byte[]? boldItalic = faces.Read(font.WChild("embedBoldItalic"));
            if (regular == null && bold == null && italic == null && boldItalic == null) continue;
            yield return new WordEmbeddedFontFamily(name!, regular, bold, italic, boldItalic) { CharacterSet = font.WChild("charset").WVal() };
        }
    }

    private sealed class EmbeddedFaceReader {
        private readonly WordPartView _fontTable;
        private readonly Dictionary<string, byte[]?> _faces = new(StringComparer.Ordinal);
        private long _retainedBytes;

        internal EmbeddedFaceReader(WordPartView fontTable) => _fontTable = fontTable;

        internal byte[]? Read(OfficeXmlNode embed) {
            if (embed.IsNone || embed.Attribute(WordXml.R, "id") is not string id || _fontTable.GetPartById(id) is not { } part) return null;
            // One normalized key is used for both the cache and decoding, so a padded key and a plain one agree.
            string? fontKey = embed.WAttr("fontKey")?.Trim();
            string cacheKey = part.PartName + "|" + (fontKey?.ToUpperInvariant() ?? string.Empty);
            if (_faces.TryGetValue(cacheKey, out byte[]? cached)) return cached;
            byte[]? face = ReadEmbeddedFace(part, fontKey);
            if (face != null) {
                if (_retainedBytes + face.Length > MaximumRetainedEmbeddedFontBytes) face = null;
                else _retainedBytes += face.Length;
            }
            _faces[cacheKey] = face;
            return face;
        }
    }

    private static byte[]? ReadEmbeddedFace(WordPartView part, string? fontKey) {
        byte[] bytes;
        try {
            bytes = (byte[])part.ReadBytes().Clone();
        } catch (Exception exception) when (exception is IOException or InvalidDataException) {
            return null;
        }
        if (bytes.Length < 32 || bytes.Length > MaximumEmbeddedFontBytes) return null;
        if (!string.IsNullOrWhiteSpace(fontKey)) {
            if (!TryReadFontKey(fontKey!, out byte[] key)) return null;
            for (int index = 0; index < 32; index++) bytes[index] ^= key[index % 16];
        }
        return HasFontSignature(bytes) ? bytes : null;
    }

    private static bool TryReadFontKey(string fontKey, out byte[] key) {
        key = new byte[16];
        var digits = new List<int>(32);
        foreach (char character in fontKey) {
            if (character is '{' or '}' or '-') continue;
            int value = character is >= '0' and <= '9' ? character - '0'
                : character is >= 'a' and <= 'f' ? character - 'a' + 10
                : character is >= 'A' and <= 'F' ? character - 'A' + 10 : -1;
            if (value < 0) return false;
            digits.Add(value);
        }
        if (digits.Count != 32) return false;
        // The key's first byte is the GUID's last pair of digits.
        for (int index = 0; index < 16; index++) {
            int pair = 30 - index * 2;
            key[index] = (byte)(digits[pair] << 4 | digits[pair + 1]);
        }
        return true;
    }

    private static bool HasFontSignature(byte[] bytes) =>
        bytes[0] == 0x00 && bytes[1] == 0x01 && bytes[2] == 0x00 && bytes[3] == 0x00 ||
        bytes[0] == (byte)'O' && bytes[1] == (byte)'T' && bytes[2] == (byte)'T' && bytes[3] == (byte)'O' ||
        bytes[0] == (byte)'t' && bytes[1] == (byte)'r' && bytes[2] == (byte)'u' && bytes[3] == (byte)'e' ||
        bytes[0] == (byte)'t' && bytes[1] == (byte)'t' && bytes[2] == (byte)'c' && bytes[3] == (byte)'f';
}
