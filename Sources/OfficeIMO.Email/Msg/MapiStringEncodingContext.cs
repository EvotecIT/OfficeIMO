using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

/// <summary>
/// Resolves and applies the ordered code-page fallbacks used by MAPI PT_STRING8 properties.
/// </summary>
internal sealed class MapiStringEncodingContext {
    // Holds only code pages that exist, so messages cannot grow it past the few the platform supports.
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<int, Encoding> StrictEncodings = new();
    private readonly int[] _candidateCodePages;
    private readonly Encoding[] _strictEncodings;

    private MapiStringEncodingContext(IEnumerable<int> candidateCodePages) {
        var codePages = new List<int>();
        var encodings = new List<Encoding>();
        foreach (int codePage in candidateCodePages) {
            if (codePages.Contains(codePage) || !TryGetStrictEncoding(codePage, out Encoding? encoding)) continue;
            codePages.Add(codePage);
            encodings.Add(encoding!);
        }
        _candidateCodePages = codePages.ToArray();
        _strictEncodings = encodings.ToArray();
    }

    internal int PrimaryCodePage => _candidateCodePages[0];

    /// <summary>The code page a writer uses for the 8-bit strings of a message: the one it names, or 1252 when that one does not exist.</summary>
    internal static int GetWritingCodePage(EmailDocument document) {
        int codePage = document.OutlookCodePage ?? 65001;
        return TryGetStrictEncoding(codePage, out _) ? codePage : 1252;
    }

    internal static MapiStringEncodingContext FromCodePage(int? codePage) {
        return new MapiStringEncodingContext(new[] { codePage.GetValueOrDefault(1252), 1252 });
    }

    internal MapiStringEncodingContext WithPreferredCodePage(int codePage) =>
        codePage == PrimaryCodePage ? this : new MapiStringEncodingContext(new[] { codePage }.Concat(_candidateCodePages));

    /// <summary>
    /// Encodes HTML with the first code page that holds every character: the one it was read with, the one of the message,
    /// or UTF-8. Returns null for half a surrogate pair, which no encoding can store.
    /// </summary>
    internal static byte[]? EncodeHtml(string html, int? sourceCodePage, int messageCodePage, out int codePage) {
        foreach (int candidate in new[] { sourceCodePage ?? messageCodePage, messageCodePage, 65001 }) {
            if (!TryGetStrictEncoding(candidate, out Encoding? encoding)) continue;
            try {
                byte[] bytes = encoding!.GetBytes(html);
                codePage = candidate;
                return bytes;
            } catch (EncoderFallbackException) {
                // The next code page can hold more characters.
            }
        }
        codePage = messageCodePage;
        return null;
    }

    internal static MapiStringEncodingContext Resolve(
        byte[] propertyStream,
        int headerLength,
        MapiStringEncodingContext? inherited) {
        var candidates = new List<int>();
        // MS-OXCMSG 2.2.1.4 assigns PidTagMessageCodepage to 8-bit strings. PidTagInternetCodepage describes the HTML and
        // is often 65001 or 28591 while the strings are in the ANSI code page of the sender.
        AddPropertyCodePage(candidates, propertyStream, headerLength, MapiKnownProperties.PidTag.MessageCodepage);
        AddPropertyCodePage(candidates, propertyStream, headerLength, MapiKnownProperties.PidTag.InternetCodepage);
        AddPropertyCodePage(candidates, propertyStream, headerLength, MapiKnownProperties.PidTag.CodePageId);

        int? localeId = ReadInt32Property(propertyStream, headerLength, MapiKnownProperties.PidTag.MessageLocaleId);
        if (localeId > 0) {
            try {
                candidates.Add(CultureInfo.GetCultureInfo(localeId.Value).TextInfo.ANSICodePage);
            } catch (ArgumentException) {
                // Invalid producer locale: continue with inherited and deterministic defaults.
            }
        }

        // Recipients and attachments usually declare no code page of their own.
        if (candidates.Count == 0 && inherited != null && Array.IndexOf(inherited._candidateCodePages, 1252) >= 0) {
            return inherited;
        }
        if (inherited != null) candidates.AddRange(inherited._candidateCodePages);
        candidates.Add(1252);
        return new MapiStringEncodingContext(candidates);
    }

    internal string Decode(byte[] bytes, IList<EmailDiagnostic> diagnostics, string location) {
        string? best = null;
        int bestReplacementCount = int.MaxValue;

        for (int index = 0; index < _candidateCodePages.Length; index++) {
            int codePage = _candidateCodePages[index];
            try {
                string decoded = _strictEncodings[index].GetString(bytes);
                if (index > 0) {
                    diagnostics.Add(new EmailDiagnostic(
                        "EMAIL_MSG_STRING8_CODEPAGE_FALLBACK",
                        string.Concat("PT_STRING8 content used code page ", codePage.ToString(CultureInfo.InvariantCulture),
                            " after the preferred code page could not decode it."),
                        OfficeDiagnosticSeverity.Warning,
                        location));
                }
                return decoded;
            } catch (DecoderFallbackException) {
                string decoded = DecodeWithReplacement(codePage, bytes);
                int replacements = CountReplacementCharacters(decoded);
                if (replacements < bestReplacementCount) {
                    best = decoded;
                    bestReplacementCount = replacements;
                }
            } catch (ArgumentException) {
                // Unsupported producer code page: try the next deterministic candidate.
            } catch (NotSupportedException) {
                // Unsupported producer code page: try the next deterministic candidate.
            }
        }

        diagnostics.Add(new EmailDiagnostic(
            "EMAIL_MSG_STRING8_CODEPAGE_RECOVERED",
            "PT_STRING8 content could not be decoded strictly; replacement decoding was used.",
            OfficeDiagnosticSeverity.Warning,
            location));
        return best ?? DecodeWithReplacement(1252, bytes);
    }

    private static void AddPropertyCodePage(List<int> candidates, byte[] stream, int headerLength,
        MapiPropertyKey<int> key) {
        int? value = ReadInt32Property(stream, headerLength, key);
        if (value.HasValue) candidates.Add(value.Value);
    }

    private static int? ReadInt32Property(byte[] stream, int headerLength, MapiPropertyKey<int> key) {
        int count = Math.Max(0, stream.Length - headerLength) / 16;
        for (int index = 0; index < count; index++) {
            int offset = headerLength + index * 16;
            uint tag = EmailBinary.ReadUInt32(stream, offset);
            if (key.MatchesIdentity((ushort)(tag >> 16)) && key.Accepts((MapiPropertyType)(ushort)tag)) {
                return EmailBinary.ReadInt32(stream, offset + 8);
            }
        }
        return null;
    }

    /// <summary>Returns the shared encoding of a code page that throws for text it cannot represent.</summary>
    internal static Encoding GetStrictEncoding(int codePage) =>
        StrictEncodings.TryGetValue(codePage, out Encoding? encoding) ? encoding
            : StrictEncodings[codePage] = OfficeCodePages.GetEncoding(codePage, EncoderFallback.ExceptionFallback,
                DecoderFallback.ExceptionFallback);

    /// <summary>
    /// Turns 8-bit strings into Unicode when the code page of the message lacks one of their characters. Text with half a
    /// surrogate pair is left as it is, because Unicode would store another character in its place.
    /// </summary>
    internal static IReadOnlyList<MapiProperty> WithEncodableStrings(IReadOnlyList<MapiProperty> properties, int codePage) {
        MapiProperty[]? result = null;
        for (int index = 0; index < properties.Count; index++) {
            MapiProperty property = properties[index];
            if (property.PropertyType is not (MapiPropertyType.String8 or MapiPropertyType.MultipleString8) ||
                IsEncodable(property, codePage) || !IsEncodable(property, 65001)) continue;
            result ??= properties.ToArray();
            result[index] = new MapiProperty(property.PropertyId,
                property.PropertyType == MapiPropertyType.String8 ? MapiPropertyType.Unicode : MapiPropertyType.MultipleUnicode,
                property.Value, property.Flags, property.Name);
        }
        return result ?? properties;
    }

    private static bool IsEncodable(MapiProperty property, int codePage) {
        if (property.PropertyType == MapiPropertyType.String8 && property.RawData != null) return true;
        try {
            Encoding encoding = GetStrictEncoding(codePage);
            if (property.PropertyType == MapiPropertyType.String8) {
                encoding.GetByteCount(Convert.ToString(property.Value, CultureInfo.InvariantCulture) ?? string.Empty);
            } else {
                foreach (object value in MsgValueWriter.GetMultipleValues(property))
                    encoding.GetByteCount(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
            }
            return true;
        } catch (EncoderFallbackException) {
            return false;
        }
    }

    private static bool TryGetStrictEncoding(int codePage, out Encoding? encoding) {
        encoding = null;
        if (codePage <= 0 || codePage == 1200 || codePage == 1201) return false;
        try {
            encoding = GetStrictEncoding(codePage);
            return true;
        } catch (ArgumentException) {
            return false;
        } catch (NotSupportedException) {
            return false;
        }
    }

    private static string DecodeWithReplacement(int codePage, byte[] bytes) {
        try {
            return OfficeCodePages.GetEncoding(
                codePage,
                EncoderFallback.ReplacementFallback,
                DecoderFallback.ReplacementFallback).GetString(bytes);
        } catch (ArgumentException) {
            return OfficeCodePages.GetEncoding(1252).GetString(bytes);
        } catch (NotSupportedException) {
            return OfficeCodePages.GetEncoding(1252).GetString(bytes);
        }
    }

    private static int CountReplacementCharacters(string value) {
        int count = 0;
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '\uFFFD') count++;
        }
        return count;
    }
}
