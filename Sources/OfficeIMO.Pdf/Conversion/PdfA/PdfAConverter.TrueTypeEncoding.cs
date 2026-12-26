using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private static readonly string[] DeclarableEncodings = { "WinAnsiEncoding", "MacRomanEncoding" };

    /// <summary>
    /// PDF/A requires a non-symbolic embedded TrueType font to declare WinAnsi or MacRoman encoding. A font that relies on the
    /// implied standard encoding gets an explicit encoding selecting the same glyph names, so every code draws the same glyph.
    /// </summary>
    private void FixTrueTypeEncoding(FontUse use, PdfDictionary descriptor, string location) {
        PdfDictionary font = use.Font;
        if (GetName(font, "Subtype") != "TrueType" || TrueTypeProgramOf(descriptor) is not PdfStream program) return;
        int flags = Resolve(descriptor.Items.TryGetValue("Flags", out PdfObject? flagValue) ? flagValue : null) is PdfNumber number ? (int)number.Value : 0;
        if ((flags & 4) != 0) {
            FixSymbolicTrueTypeEncoding(use, descriptor, program, location);
            return;
        }
        if (StreamDecoder.TryDecode(program, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects) && ReadCmapEncodings(data) is { Count: 1 } maps && maps[0] == (3, 0)) {
            // Viewers find the glyphs of this program by code already, so the font is a symbolic one.
            if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                    "Marked the TrueType font as symbolic, as PDF/A requires of a program whose only character map is a symbol one; every code selects the same glyph.", font)) {
                descriptor.Items["Flags"] = new PdfNumber((flags | 4) & ~32);
                FixSymbolicTrueTypeEncoding(use, descriptor, program, location);
            }
            return;
        }
        PdfObject? encoding = Resolve(font.Items.TryGetValue("Encoding", out PdfObject? encodingValue) ? encodingValue : null);
        if (encoding is PdfName { Name: "WinAnsiEncoding" or "MacRomanEncoding" }) return;
        if (encoding is PdfDictionary existing && GetName(existing, "BaseEncoding") is string declared && declared is "WinAnsiEncoding" or "MacRomanEncoding") {
            if (_part != 1 && !existing.Items.ContainsKey("Differences")) return;
            string?[] declaredNames = BuildSimpleEncoding(font);
            string?[] baseNames = PdfFontEncodingNames.Get(declared)!;
            if (_part != 1 && HasWindowsUnicodeCmap(program)) {
                ListDifferences(use, existing, declaredNames, baseNames, location);
                return;
            }
            // Differences need a (3,1) cmap. Entries for codes the pages never draw can go without changing any glyph.
            if (use.Codes.Any(code => !string.Equals(declaredNames[code], baseNames[code], StringComparison.Ordinal))) {
                AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                    _part == 1 ? "The embedded TrueType font changes drawn codes with Differences, which PDF/A-1 forbids; choose PDF/A-2 or later."
                        : "The embedded TrueType font changes drawn codes with Differences but has no Windows Unicode cmap, which PDF/A requires.", font);
                return;
            }
            if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                    "Declared the encoding by name, without Differences for codes the pages never draw, as this PDF/A part requires for the font.", font)) {
                font.Items["Encoding"] = new PdfName(declared);
            }
            return;
        }

        string?[] names = BuildSimpleEncoding(font);
        foreach (string baseEncoding in DeclarableEncodings) {
            string?[] baseNames = PdfFontEncodingNames.Get(baseEncoding)!;
            if (use.Codes.All(code => names[code] is null || string.Equals(names[code], baseNames[code], StringComparison.Ordinal))) {
                if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                        "Declared /" + baseEncoding + ", which selects the same glyphs for every drawn code, as PDF/A requires for TrueType fonts.", font)) {
                    font.Items["Encoding"] = new PdfName(baseEncoding);
                }
                return;
            }
        }

        names = names.Select((name, code) => name is null || !use.Codes.Contains(code) ? name : GetListedGlyphName(name) ?? name).ToArray();
        bool namesAreStandard = use.Codes.All(code => names[code] is null || GetListedGlyphName(names[code]!) is not null);
        if (_part != 1 && namesAreStandard && HasWindowsUnicodeCmap(program)) {
            if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                    "Declared WinAnsi encoding with differences that select the same glyph names for every drawn code, as PDF/A requires for TrueType fonts.", font)) {
                string?[] winAnsi = PdfFontEncodingNames.Get("WinAnsiEncoding")!;
                var dictionary = new PdfDictionary();
                dictionary.Items["Type"] = new PdfName("Encoding");
                dictionary.Items["BaseEncoding"] = new PdfName("WinAnsiEncoding");
                dictionary.Items["Differences"] = BuildDifferences(names, winAnsi, use.Codes);
                font.Items["Encoding"] = dictionary;
            }
            return;
        }
        AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
            "The embedded TrueType font has no WinAnsi or MacRoman encoding, and its glyphs cannot be selected the same way with one.", font);
    }

    private static PdfArray BuildDifferences(string?[] names, string?[] baseNames, IEnumerable<int> codes) {
        var differences = new PdfArray();
        int previous = -2;
        foreach (int code in codes) {
            if (names[code] is not string name || string.Equals(baseNames[code], name, StringComparison.Ordinal)) continue;
            if (code != previous + 1) differences.Items.Add(new PdfNumber(code));
            differences.Items.Add(new PdfName(name));
            previous = code;
        }
        return differences;
    }

    /// <summary>PDF/A allows only names from the Adobe Glyph List in the Differences of a non-symbolic TrueType font.</summary>
    private void ListDifferences(FontUse use, PdfDictionary encoding, string?[] names, string?[] baseNames, string location) {
        string?[] listed = names.Select((name, code) => name is null || string.Equals(name, baseNames[code], StringComparison.Ordinal) ? name : GetListedGlyphName(name)).ToArray();
        if (names.SequenceEqual(listed, StringComparer.Ordinal)) return;
        List<int> unlisted = use.Codes.Where(code => names[code] is not null && listed[code] is null).ToList();
        if (unlisted.Count > 0) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "The embedded TrueType font gives the drawn code(s) " + FormatCodes(unlisted) + " glyph names outside the Adobe Glyph List, which PDF/A forbids.", use.Font);
            return;
        }
        if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Replaced encoding Differences with the Adobe Glyph List names of the same characters, as PDF/A requires, and removed unlisted names of codes the pages never draw.", use.Font)) {
            // Another font may share the encoding and draw the codes whose names are left out here.
            var own = new PdfDictionary();
            foreach (KeyValuePair<string, PdfObject> entry in encoding.Items) own.Items[entry.Key] = entry.Value;
            own.Items["Differences"] = BuildDifferences(listed, baseNames, Enumerable.Range(0, listed.Length));
            use.Font.Items["Encoding"] = own;
        }
    }

    /// <summary>
    /// PDF/A selects the glyphs of a symbolic TrueType font by code alone, so the font has no Encoding and its program has a
    /// (3,0) cmap or a single one. An Encoding that names the same glyphs is removed, keeping its text in a ToUnicode map.
    /// </summary>
    private void FixSymbolicTrueTypeEncoding(FontUse use, PdfDictionary descriptor, PdfStream program, string location) {
        PdfDictionary font = use.Font;
        if (!StreamDecoder.TryDecode(program, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects)) return;
        List<(int Platform, int Encoding)> cmaps = ReadCmapEncodings(data);
        if (cmaps.Count > 1 && !cmaps.Contains((3, 0))) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "The embedded symbolic TrueType font has several character maps but no Windows symbol one, which PDF/A requires.", font);
            return;
        }
        if (_part == 1 && cmaps.Count > 1) KeepSymbolCharacterMap(descriptor, program, data, location);
        if (Resolve(font.Items.TryGetValue("Encoding", out PdfObject? encoding) ? encoding : null) is null or PdfNull) return;
        Func<byte, string> decode = CreateNameDecoder(font);
        List<int> different = use.Codes.Where(code => PdfTrueTypeUnicodeCmap.ResolveNamedCodeGlyph(data, code, decode) is int named && named > 0 &&
            named != PdfTrueTypeUnicodeCmap.ResolveSymbolicCodeGlyph(data, code)).ToList();
        if (different.Count > 0) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "The embedded symbolic TrueType font has an Encoding, which PDF/A forbids, and the code(s) " + FormatCodes(different) + " would draw other glyphs without it.", font);
            return;
        }
        if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Removed the Encoding of the symbolic TrueType font, which PDF/A forbids; every drawn code selects the same glyph without it.", font)) return;
        font.Items.Remove("Encoding");
        if (font.Items.ContainsKey("ToUnicode")) return;
        var mapping = new SortedDictionary<int, string>();
        foreach (int code in use.Codes) {
            string text = decode((byte)code);
            if (IsValidUnicode(text)) mapping[code] = text;
        }
        if (mapping.Count > 0) font.Items["ToUnicode"] = AddObject(BuildToUnicodeStream(mapping, 1, null));
    }

    /// <summary>
    /// PDF/A validators find the glyphs of a non-symbolic TrueType program only through a (3,1) or (1,0) cmap. A program whose Unicode
    /// cmap uses only the Unicode platform gets a (3,1) record pointing at that same subtable, so every glyph lookup is unchanged.
    /// </summary>
    private void AddWindowsUnicodeCmapRecord(FontUse use, PdfDictionary descriptor, string location) {
        if (!use.Visible || GetName(use.Font, "Subtype") != "TrueType") return;
        int flags = Resolve(descriptor.Items.TryGetValue("Flags", out PdfObject? flagValue) ? flagValue : null) is PdfNumber number ? (int)number.Value : 0;
        if ((flags & 4) != 0 || !descriptor.Items.TryGetValue("FontFile2", out PdfObject? fileValue) || Resolve(fileValue) is not PdfStream program ||
            !StreamDecoder.TryDecode(program, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects)) return;
        if (PdfTrueTypeUnicodeCmap.TryAddWindowsUnicodeRecord(data) is not byte[] patched) return;
        if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Listed the font program's Unicode cmap under the Windows Unicode platform, as PDF/A requires; glyph selection is unchanged.", program)) return;
        program.Dictionary.Items.Remove("DecodeParms");
        program.Dictionary.Items["Length1"] = new PdfNumber(patched.Length);
        ReplaceStreamData(program, ObjectNumberOf(fileValue), PdfFlateEncoder.Compress(patched, _cancellationToken), new PdfName("FlateDecode"));
    }

    private bool HasWindowsUnicodeCmap(PdfStream program) =>
        StreamDecoder.TryDecode(program, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects) && HasWindowsUnicodeCmap(data);

    private Func<byte, string> CreateNameDecoder(PdfDictionary font) {
        string?[] names = BuildSimpleEncoding(font);
        return code => names[code] is string name && ResourceResolver.TryDecodeStandardGlyphName(name, out string? text) ? text ?? string.Empty : string.Empty;
    }

    /// <summary>
    /// Returns the Adobe Glyph List name of the character a glyph name stands for, or null when it has none. Names such as
    /// uni0041 name characters too, but PDF/A accepts only listed names, and both select the same glyph through the cmap.
    /// </summary>
    private static string? GetListedGlyphName(string name) {
        if (!ResourceResolver.TryDecodeStandardGlyphName(name, out string? text)) return null;
        bool constructed = name.IndexOf('.') > 0 || name.IndexOf('_') > 0 ||
            name.Length >= 5 && name[0] == 'u' && name.Skip(name.StartsWith("uni", StringComparison.Ordinal) ? 3 : 1).All(Uri.IsHexDigit);
        if (!constructed) return name;
        foreach (string encoding in new[] { "WinAnsiEncoding", "MacRomanEncoding", "StandardEncoding" }) {
            foreach (string? listed in PdfFontEncodingNames.Get(encoding)!) {
                // The list gives these names to the mathematical signs and the Symbol encoding to the Greek letters, so viewers
                // disagree on the glyph they select.
                if (listed is null or "Delta" or "Omega") continue;
                if (ResourceResolver.TryDecodeStandardGlyphName(listed, out string? listedText) && string.Equals(text, listedText, StringComparison.Ordinal)) return listed;
            }
        }
        return null;
    }

    /// <summary>True when an sfnt program has a (3,1) Windows Unicode cmap, which PDF/A requires for encodings with Differences.</summary>
    internal static bool HasWindowsUnicodeCmap(byte[] data) => ReadCmapEncodings(data).Contains((3, 1));

    /// <summary>Lists the platform and encoding of every cmap subtable of an sfnt program.</summary>
    private static List<(int Platform, int Encoding)> ReadCmapEncodings(byte[] data) {
        var encodings = new List<(int, int)>();
        if (data.Length < 12) return encodings;
        int tables = (data[4] << 8) | data[5];
        for (int table = 0; table < tables; table++) {
            int record = 12 + table * 16;
            if (record + 16 > data.Length) break;
            if (data[record] != 'c' || data[record + 1] != 'm' || data[record + 2] != 'a' || data[record + 3] != 'p') continue;
            int offset = (data[record + 8] << 24) | (data[record + 9] << 16) | (data[record + 10] << 8) | data[record + 11];
            if (offset < 0 || offset > data.Length - 4) break;
            int count = (data[offset + 2] << 8) | data[offset + 3];
            for (int entry = 0; entry < count; entry++) {
                int at = offset + 4 + entry * 8;
                if (at + 4 > data.Length) break;
                encodings.Add(((data[at] << 8) | data[at + 1], (data[at + 2] << 8) | data[at + 3]));
            }
            break;
        }
        return encodings;
    }
}
