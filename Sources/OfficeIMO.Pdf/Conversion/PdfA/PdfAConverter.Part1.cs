using OfficeIMO.Drawing;
using System.Globalization;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

/// <summary>
/// The rules that only PDF/A-1 has. It builds on PDF 1.4, so transparency, layers, JPEG 2000 and everything newer is out.
/// What changes no pixel is fixed; anything transparent refuses the source, because flattening it would redraw the page.
/// </summary>
internal sealed partial class PdfAConverter {
    private const int MaximumArrayItems = 8191;
    private const int MaximumDictionaryEntries = 4095;
    private const double MaximumReal = 32767D;

    private static readonly HashSet<string> AnnotationTypesPart1 = new(StringComparer.Ordinal) {
        "Text", "Link", "FreeText", "Line", "Square", "Circle", "Highlight", "Underline", "Squiggly", "StrikeOut", "Stamp", "Ink",
        "Popup", "Widget", "PrinterMark", "TrapNet"
    };

    private static readonly HashSet<string> StructureTypesPart1 = new(StringComparer.Ordinal) {
        "Document", "Part", "Art", "Sect", "Div", "BlockQuote", "Caption", "TOC", "TOCI", "Index", "NonStruct", "Private",
        "P", "H", "H1", "H2", "H3", "H4", "H5", "H6", "L", "LI", "Lbl", "LBody", "Table", "TR", "TH", "TD",
        "Span", "Quote", "Note", "Reference", "BibEntry", "Code", "Link", "Figure", "Formula", "Form"
    };

    /// <summary>
    /// Checks a file as it is, without changing it. Every returned line names an object that breaks a rule of the PDF/A part.
    /// </summary>
    internal static IReadOnlyList<string> Check(PdfReadDocument document, PdfComplianceProfile profile, CancellationToken cancellationToken) {
        // The checks may resolve objects that a caller still reads, but verification never writes to them.
        var converter = new PdfAConverter(document, new PdfAExportOptions { Profile = profile }, cancellationToken) { _verifyOnly = true };
        try {
            converter.Run();
        } catch (Exception exception) when (IsReadFailure(exception, cancellationToken)) {
            converter.AddViolation(PdfAConversionRefusalReason.SourceUnreadable, "document", "The PDF could not be read completely: " + exception.Message, (int?)null);
        }
        return converter._violations.Select(static violation => violation.ToString())
            .Concat(converter._changes.Select(static change => change.ToString())).Distinct(StringComparer.Ordinal).ToList();
    }

    private void CheckOpaqueGraphicsState(PdfDictionary state, string location) {
        PdfObject? mask = Resolve(state.Items.TryGetValue("SMask", out PdfObject? maskValue) ? maskValue : null);
        if (mask is not (null or PdfNull or PdfName { Name: "None" })) RefuseTransparency(state, location, "a soft mask");
        foreach (string key in new[] { "CA", "ca" }) {
            if (ReadNumber(state, key) is double opacity && opacity != 1D) {
                RefuseTransparency(state, location, "the opacity " + opacity.ToString("0.###", CultureInfo.InvariantCulture));
            }
        }
        PdfObject? blend = Resolve(state.Items.TryGetValue("BM", out PdfObject? blendValue) ? blendValue : null);
        IEnumerable<PdfObject?> modes = blend is PdfArray array ? array.Items.Select(Resolve) : new[] { blend };
        if (modes.FirstOrDefault(static mode => NameOf(mode) is not (null or "Normal" or "Compatible")) is PdfName blendMode) {
            RefuseTransparency(state, location, "the blend mode " + blendMode.Name);
        }
    }

    private void RefuseTransparency(PdfObject owner, string location, string what) =>
        AddViolation(PdfAConversionRefusalReason.ForbiddenGraphicsState, location,
            "The page draws with " + what + ". PDF/A-1 forbids transparency; choose PDF/A-2 or later to keep it.", owner);

    private readonly List<(PdfObject Owner, string Location, PdfObject Space)> _removedGroupSpaces = new();

    /// <summary>
    /// A transparency group without anything transparent in it draws like the same content without the group. Its colour space
    /// has to match the output intent, which <see cref="ProcessColor"/> knows: another one converts the colours painted in it.
    /// </summary>
    private void RemoveTransparencyGroup(PdfDictionary owner, string location, PdfObject ownerObject) {
        if (ResolveDictionary(owner.Items.TryGetValue("Group", out PdfObject? group) ? group : null) is not PdfDictionary dictionary ||
            GetName(dictionary, "S") != "Transparency") return;
        if (Change(PdfAConversionChangeKind.XObjectUpdated, location,
                "Removed a transparency group, which PDF/A-1 forbids. Nothing in the file is transparent, so the page draws the same.", ownerObject)) {
            owner.Items.Remove("Group");
            if (dictionary.Items.TryGetValue("CS", out PdfObject? space)) _removedGroupSpaces.Add((ownerObject, location, space));
        }
    }

    /// <summary>
    /// Whether colours painted in a removed group come out the same: its space is the output intent's, or everything the file
    /// paints is already in it. An ICC-based space is compared by the colours that its profile and the output profile describe.
    /// </summary>
    private bool KeepsColorsWithoutGroup(PdfObject space, int outputComponents, byte[] outputProfile) {
        PdfObject? resolved = Resolve(space);
        if (NameOf(resolved) is string family) {
            int components = family switch { "DeviceGray" => 1, "DeviceRGB" => 3, "DeviceCMYK" => 4, _ => 0 };
            return components == outputComponents ||
                components > 0 && _checkedColorSpaces.Count == 0 && _deviceColors.All(use => use.Family == family);
        }
        return resolved is PdfArray { Items.Count: > 1 } array && NameOf(Resolve(array.Items[0])) == "ICCBased" && Resolve(array.Items[1]) is PdfStream stream &&
            StreamDecoder.TryDecode(stream, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] profile, _objects) &&
            DescribeSameColors(profile, outputProfile);
    }

    private static bool DescribeSameColors(byte[] first, byte[] second) {
        if (first.SequenceEqual(second)) return true;
        if (!OfficeIccColorProfile.TryCreate(first, out OfficeIccColorProfile? one) || !OfficeIccColorProfile.TryCreate(second, out OfficeIccColorProfile? other) ||
            one!.ComponentCount != other!.ComponentCount || one.ComponentCount > 4) return false;
        // Every combination of none, half and full of each component. Editions of one colour space differ by rounding only.
        const int tolerance = 3;
        var components = new double[one.ComponentCount];
        int samples = 1;
        for (int index = 0; index < components.Length; index++) samples *= 3;
        for (int sample = 0; sample < samples; sample++) {
            for (int index = 0, rest = sample; index < components.Length; index++, rest /= 3) components[index] = rest % 3 / 2D;
            if (!one.TryConvert(components, out OfficeColor a) || !other.TryConvert(components, out OfficeColor b) ||
                Math.Abs(a.R - b.R) > tolerance || Math.Abs(a.G - b.G) > tolerance || Math.Abs(a.B - b.B) > tolerance) return false;
        }
        return true;
    }

    /// <summary>Drops an image's soft mask when every sample of it is opaque, and refuses one that hides or blends anything.</summary>
    private void CheckImageOpacity(PdfStream image, string location) {
        PdfDictionary dictionary = image.Dictionary;
        if (Resolve(dictionary.Items.TryGetValue("SMask", out PdfObject? value) ? value : null) is not PdfStream mask) return;
        if (!IsOpaqueMask(mask)) {
            RefuseTransparency(image, location, "an image that has a soft mask");
            return;
        }
        if (Change(PdfAConversionChangeKind.XObjectUpdated, location, "Removed a soft mask that hides nothing, which PDF/A-1 forbids; the image draws the same.", image)) {
            dictionary.Items.Remove("SMask");
        }
    }

    private readonly Dictionary<PdfStream, bool> _opaqueMasks = new();

    private bool IsOpaqueMask(PdfStream mask) {
        if (!_opaqueMasks.TryGetValue(mask, out bool opaque)) {
            opaque = ReadMaskOpacity(mask);
            _opaqueMasks.Add(mask, opaque);
        }
        return opaque;
    }

    private bool ReadMaskOpacity(PdfStream mask) =>
        ReadNumber(mask.Dictionary, "BitsPerComponent") == 8D && !mask.Dictionary.Items.ContainsKey("Decode") && !mask.Dictionary.Items.ContainsKey("Matte") &&
        LastFilterName(mask.Dictionary) is not ("DCTDecode" or "JPXDecode") &&
        ReadNumber(mask.Dictionary, "Width") * ReadNumber(mask.Dictionary, "Height") is double samples && samples >= 1D &&
        StreamDecoder.TryDecode(mask, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects) &&
        data.Length >= samples && data.All(static sample => sample == byte.MaxValue);

    /// <summary>Layers that are all shown can go; one that starts hidden would appear on the page.</summary>
    private void RemoveLayers(PdfDictionary catalog) {
        if (!catalog.Items.TryGetValue("OCProperties", out PdfObject? layers)) return;
        PdfDictionary? properties = ResolveDictionary(layers);
        PdfDictionary? state = properties is null ? null : ResolveDictionary(properties.Items.TryGetValue("D", out PdfObject? value) ? value : null);
        bool hides = state is not null && (GetName(state, "BaseState") is "OFF" or "Unchanged" ||
            Resolve(state.Items.TryGetValue("OFF", out PdfObject? off) ? off : null) is PdfArray { Items.Count: > 0 });
        // Usage applications can hide a layer on screen or in print although the configuration shows it.
        foreach (PdfPageOptionalContentVisibility.DocumentState shown in new[] {
            PdfPageOptionalContentVisibility.CreateDocumentState(catalog, _objects, PdfReadLimits.DefaultMaxContentNestingDepth, _cancellationToken),
            PdfPageOptionalContentVisibility.CreatePrintDocumentState(catalog, _objects, PdfReadLimits.DefaultMaxContentNestingDepth, _cancellationToken)
        }) {
            hides |= shown.HiddenObjectNumbers.Count > 0 || shown.UnsupportedGroupNumbers.Count > 0 || shown.HasUnsupportedViewUsageApplications;
        }
        _hadLayers = true;
        if (hides) {
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, "catalog",
                "The PDF has hidden layers. PDF/A-1 forbids layers, and removing them would show the hidden content; choose PDF/A-2 or later.", catalog);
        } else if (Change(PdfAConversionChangeKind.OptionalContentUpdated, "catalog",
                "Removed the layers (OCProperties), which PDF/A-1 forbids; all of them are shown, so the page draws the same.", catalog, OfficeConversionLossKind.Omission)) {
            catalog.Items.Remove("OCProperties");
        }
    }

    private bool _hadLayers;
    private bool _refusedMembership;

    /// <summary>A membership (OCMD) shows or hides content by the state of its layers, which no longer exists once the layers are removed.</summary>
    private void CheckLayerMembership(string? type, string location, PdfObject? owner) {
        if (!_hadLayers || type != "OCMD" || _refusedMembership) return;
        _refusedMembership = true;
        AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
            "Content depends on a layer membership (OCMD). PDF/A-1 forbids layers, and removing them could show or hide that content; choose PDF/A-2 or later.", owner);
    }

    private void CheckAnnotationOpacity(PdfDictionary annotation, string location) {
        if (ReadNumber(annotation, "CA") is double opacity && opacity != 1D) {
            RefuseTransparency(annotation, location, "an annotation of the opacity " + opacity.ToString("0.###", CultureInfo.InvariantCulture));
        }
    }

    private static bool ExceedsLimitsOfPart1(PdfObject value) => value switch {
        PdfNumber number => IsLargeReal(number.Value),
        PdfArray array => array.Items.Count > MaximumArrayItems,
        PdfDictionary dictionary => dictionary.Items.Count > MaximumDictionaryEntries,
        PdfStream stream => stream.Dictionary.Items.Count > MaximumDictionaryEntries,
        _ => false
    };

    private static bool ExceedsOperandLimitsOfPart1(object operand) => operand switch {
        double number => IsLargeReal(number),
        double[] numbers => numbers.Length > MaximumArrayItems || Array.Exists(numbers, IsLargeReal),
        List<object> items => items.Count > MaximumArrayItems || items.Exists(ExceedsOperandLimitsOfPart1),
        _ => false
    };

    private static bool IsLargeReal(double value) => Math.Abs(value) > MaximumReal && value != Math.Floor(value);

    /// <summary>
    /// PDF/A-1 requires a subset font to list what it holds: a Type 1 subset its glyph names (CharSet), a CID subset its CIDs
    /// (CIDSet). Both are written from the font program, so they agree with it.
    /// </summary>
    private void WriteSubsetContents(PdfDictionary font, PdfDictionary descriptor, string location, bool composite) {
        if (GetName(font, "BaseFont") is not string name || !HasSubsetTag(name)) return;
        if (composite) {
            if (ReadProgramCids(font, descriptor) is not byte[] expected) return;
            if (Resolve(descriptor.Items.TryGetValue("CIDSet", out PdfObject? value) ? value : null) is PdfStream existing &&
                StreamDecoder.TryDecode(existing, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] listed, _objects) &&
                ListsAll(listed, expected)) return;
            if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location, "Listed the CIDs of the font subset (CIDSet), as PDF/A-1 requires.", descriptor)) return;
            var dictionary = new PdfDictionary();
            dictionary.Items["Filter"] = new PdfName("FlateDecode");
            descriptor.Items["CIDSet"] = AddObject(new PdfStream(dictionary, PdfFlateEncoder.Compress(expected, _cancellationToken)));
            return;
        }
        if (GetName(font, "Subtype") is not ("Type1" or "MMType1") || !TryReadCompactProgram(descriptor, out PdfCffFontProgram? program, out _) ||
            program!.GlyphNames is not string[] glyphNames) return;
        string charSet = string.Concat(glyphNames.Where(static glyph => glyph != ".notdef").Distinct(StringComparer.Ordinal).Select(static glyph => "/" + glyph));
        if (TextOf(descriptor, "CharSet") is string current && SplitNames(current).SetEquals(SplitNames(charSet))) return;
        if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location, "Listed the glyph names of the font subset (CharSet), as PDF/A-1 requires.", descriptor)) {
            descriptor.Items["CharSet"] = new PdfStringObj(charSet);
        }
    }

    private static bool HasSubsetTag(string name) => name.Length > 7 && name[6] == '+' && name.Take(6).All(static letter => letter is >= 'A' and <= 'Z');

    private static readonly char[] NameSeparators = { '/', ' ' };

    private static HashSet<string> SplitNames(string names) => new(names.Split(NameSeparators, StringSplitOptions.RemoveEmptyEntries), StringComparer.Ordinal);

    /// <summary>A list may also name glyphs without an outline, such as the space.</summary>
    private static bool ListsAll(byte[] listed, byte[] expected) {
        for (int index = 0; index < expected.Length; index++) {
            if ((expected[index] & ~(index < listed.Length ? listed[index] : 0)) != 0) return false;
        }
        return true;
    }

    /// <summary>The CIDs whose glyphs a CID font program holds, as the bitmap a CIDSet stream stores.</summary>
    private byte[]? ReadProgramCids(PdfDictionary font, PdfDictionary descriptor) {
        IEnumerable<int> cids;
        if (TryReadTrueTypeProgram(descriptor, out byte[] sfnt)) {
            PdfObject? map = Resolve(font.Items.TryGetValue("CIDToGIDMap", out PdfObject? value) ? value : null);
            byte[] glyphMap = Array.Empty<byte>();
            if (map is PdfStream stream && !StreamDecoder.TryDecode(stream, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out glyphMap, _objects)) return null;
            if (!SfntGlyphPresence.TryRead(sfnt, out bool[] present)) return null;
            int count = glyphMap.Length == 0 ? present.Length : glyphMap.Length / 2;
            cids = Enumerable.Range(0, count).Where(cid => MapCid(glyphMap, cid) is int glyph && (cid == 0 || glyph > 0 && glyph < present.Length && present[glyph]));
        } else if (TryReadCompactProgram(descriptor, out PdfCffFontProgram? program, out _)) {
            cids = program!.Cids ?? Enumerable.Range(0, program.GlyphCount);
        } else {
            return null;
        }
        int[] listed = cids.ToArray();
        if (listed.Length == 0) return null;
        var bits = new byte[listed.Max() / 8 + 1];
        foreach (int cid in listed) bits[cid >> 3] |= (byte)(0x80 >> (cid & 7));
        return bits;
    }

    /// <summary>Tells which glyphs of a TrueType program have an outline.</summary>
    private static class SfntGlyphPresence {
        internal static bool TryRead(byte[] data, out bool[] present) {
            present = Array.Empty<bool>();
            int loca = 0, locaLength = 0, glyphs = 0;
            bool wide = false;
            for (int table = 0, count = data.Length < 12 ? 0 : data[4] << 8 | data[5]; table < count && 28 + table * 16 <= data.Length; table++) {
                int record = 12 + table * 16;
                int offset = Read32(data, record + 8), length = Read32(data, record + 12);
                if (offset < 0 || length < 0 || offset > data.Length - length) return false;
                switch (Encoding.ASCII.GetString(data, record, 4)) {
                    case "loca": (loca, locaLength) = (offset, length); break;
                    case "maxp" when length >= 6: glyphs = data[offset + 4] << 8 | data[offset + 5]; break;
                    case "head" when length >= 52: wide = data[offset + 51] == 1; break;
                }
            }
            int size = wide ? 4 : 2;
            if (glyphs == 0 || locaLength < (glyphs + 1) * size) return false;
            int At(int index) => wide ? Read32(data, loca + index * 4) : data[loca + index * 2] << 8 | data[loca + index * 2 + 1];
            present = Enumerable.Range(0, glyphs).Select(glyph => At(glyph) != At(glyph + 1)).ToArray();
            return true;
        }

        private static int Read32(byte[] data, int at) => data[at] << 24 | data[at + 1] << 16 | data[at + 2] << 8 | data[at + 3];
    }

    /// <summary>
    /// PDF/A-1 allows a symbolic TrueType program one character map. Viewers use the Windows symbol one, so the others can go.
    /// The font gets a program of its own, because a nonsymbolic font can share the original and select glyphs by its other maps.
    /// </summary>
    private void KeepSymbolCharacterMap(PdfDictionary descriptor, PdfStream program, byte[] data, string location) {
        for (int table = 0, tables = data[4] << 8 | data[5]; table < tables; table++) {
            int record = 12 + table * 16;
            if (record + 16 > data.Length) break;
            if (Encoding.ASCII.GetString(data, record, 4) != "cmap") continue;
            int offset = data[record + 8] << 24 | data[record + 9] << 16 | data[record + 10] << 8 | data[record + 11];
            int count = data[offset + 2] << 8 | data[offset + 3];
            for (int entry = 0; entry < count; entry++) {
                int at = offset + 4 + entry * 8;
                if (at + 8 > data.Length || (data[at] << 8 | data[at + 1]) != 3 || (data[at + 2] << 8 | data[at + 3]) != 0) continue;
                if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                        "Kept only the Windows symbol character map of the symbolic TrueType program, as PDF/A-1 requires; every code selects the same glyph.", program)) return;
                byte[] patched = (byte[])data.Clone();
                Buffer.BlockCopy(data, at, patched, offset + 4, 8);
                patched[offset + 2] = 0;
                patched[offset + 3] = 1;
                var dictionary = new PdfDictionary();
                dictionary.Items["Length1"] = new PdfNumber(patched.Length);
                dictionary.Items["Filter"] = new PdfName("FlateDecode");
                descriptor.Items["FontFile2"] = AddObject(new PdfStream(dictionary, PdfFlateEncoder.Compress(patched, _cancellationToken)));
                return;
            }
        }
    }

    /// <summary>PDF/A-1 allows an OpenType font only as its bare CFF program, which holds the same outlines.</summary>
    private void UnwrapOpenTypeProgram(PdfDictionary descriptor, PdfStream program, byte[] cff, bool composite, string location) {
        if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Stored the CFF program of an OpenType font on its own, as PDF/A-1 requires; the outlines are unchanged.", program)) return;
        var dictionary = new PdfDictionary();
        dictionary.Items["Subtype"] = new PdfName(composite ? "CIDFontType0C" : "Type1C");
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        descriptor.Items.Remove("FontFile2");
        descriptor.Items["FontFile3"] = AddObject(new PdfStream(dictionary, PdfFlateEncoder.Compress(cff, _cancellationToken)));
    }

    /// <summary>Level A: a marked, tagged document whose structure types lead to those PDF 1.4 defines, with valid languages.</summary>
    private void CheckTaggedStructure(PdfDictionary catalog) {
        PdfDictionary? markInfo = ResolveDictionary(catalog.Items.TryGetValue("MarkInfo", out PdfObject? mark) ? mark : null);
        PdfDictionary? root = ResolveDictionary(catalog.Items.TryGetValue("StructTreeRoot", out PdfObject? tree) ? tree : null);
        if (markInfo is null || ReadBoolean(markInfo, "Marked") != true || root is null) {
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, "catalog", "PDF/A-1a requires a tagged document with a structure tree.", catalog);
            return;
        }
        PdfDictionary? roles = ResolveDictionary(root.Items.TryGetValue("RoleMap", out PdfObject? roleMap) ? roleMap : null);
        List<PdfDictionary> elements = CollectStructureElements(root);
        var reached = new HashSet<PdfObject>(elements, ReferenceComparer.Instance);
        foreach (PdfDictionary dictionary in elements.Concat(_objects.Values.Select(static entry => entry.Value).OfType<PdfDictionary>().Where(value => !reached.Contains(value)))) {
            if (TextOf(dictionary, "Lang") is string language && !IsLanguageIdentifier(language)) {
                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, ObjectNumberOf(dictionary) is int number ? "object " + number.ToString(CultureInfo.InvariantCulture) : "structure tree",
                    "The language '" + language + "' is not one PDF/A-1a allows: subtags of one to eight letters, separated by hyphens.", dictionary);
            }
            if (!reached.Contains(dictionary) && GetName(dictionary, "Type") != "StructElem" || GetName(dictionary, "S") is not string type) continue;
            string? role = type;
            for (int step = 0; role is not null && !StructureTypesPart1.Contains(role) && step < 32; step++) role = roles is null ? null : GetName(roles, role);
            if (role is null || !StructureTypesPart1.Contains(role)) {
                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, "structure tree",
                    "The structure type " + type + " is not one PDF 1.4 defines, and the role map leads it to none.", root);
            }
        }
    }

    private static bool IsLanguageIdentifier(string language) =>
        language.Length == 0 || language.Split('-').All(static part => part.Length is >= 1 and <= 8 && part.All(static letter => letter is >= 'a' and <= 'z' or >= 'A' and <= 'Z'));
}
