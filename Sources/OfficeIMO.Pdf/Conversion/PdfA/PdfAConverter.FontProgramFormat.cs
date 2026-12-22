using System.Globalization;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    // Dictionaries of the programs that checked descriptors name through FontFile3, the only entry that depends on their Subtype.
    private readonly HashSet<PdfObject> _subtypedFontPrograms = new(ReferenceComparer.Instance);

    /// <summary>
    /// PDF/A counts a font as embedded only when its program is one the font type allows, stored under the descriptor key and
    /// Subtype for that format. Viewers go by the program's own bytes, so a program filed under another key is filed correctly
    /// here; one that is empty, unreadable or of a format the font type cannot use refuses the source.
    /// </summary>
    /// <param name="use">The font as the pages use it.</param>
    /// <param name="programFont">The simple font, or the descendant of a composite one.</param>
    /// <param name="descriptor">The font descriptor that names the program.</param>
    /// <param name="location">Where the font is used, for the report.</param>
    /// <returns>True when the program can be checked further.</returns>
    private bool NormalizeFontProgram(FontUse use, PdfDictionary programFont, PdfDictionary descriptor, string location) {
        string fontType = GetName(programFont, "Subtype") ?? string.Empty;
        bool composite = fontType is "CIDFontType0" or "CIDFontType2";
        bool trueType = fontType is "TrueType" or "CIDFontType2";
        foreach (string key in new[] { "FontFile2", "FontFile3", "FontFile" }) {
            if (!descriptor.Items.TryGetValue(key, out PdfObject? value) || Resolve(value) is not PdfStream program) continue;
            string? defect = null;
            string targetKey = key;
            string? targetSubtype = null;
            if (!StreamDecoder.TryDecode(program, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects) || data.Length < 4) {
                defect = "is empty or cannot be decoded";
            } else if (data[0] == 't' && data[1] == 't' && data[2] == 'c' && data[3] == 'f') {
                defect = "is a font collection, which PDF does not allow";
            } else if (data[0] == 0 && data[1] == 1 && data[2] == 0 && data[3] == 0 || data[0] == 't' && data[1] == 'r' && data[2] == 'u' && data[3] == 'e') {
                if (!trueType) defect = "has TrueType outlines, which a " + fontType + " font cannot use";
                else if (key != "FontFile3" || GetName(program.Dictionary, "Subtype") != "OpenType") targetKey = "FontFile2";
            } else if (data[0] == 'O' && data[1] == 'T' && data[2] == 'T' && data[3] == 'O') {
                if (!trueType) (targetKey, targetSubtype) = ("FontFile3", "OpenType");
                else if (!composite) defect = "has CFF outlines, which a " + fontType + " font cannot use";
            } else if (data[0] == 1 && data[2] >= 4 && data[3] is >= 1 and <= 4) {
                if (trueType) defect = "has CFF outlines, which a " + fontType + " font cannot use";
                else (targetKey, targetSubtype) = ("FontFile3", composite ? "CIDFontType0C" : "Type1C");
            } else if (data[0] == 0x80 && data[1] == 1 || data[0] == '%' && data[1] == '!') {
                if (trueType || composite) defect = "is a Type 1 program, which a " + fontType + " font cannot use";
                else targetKey = "FontFile";
            } else if (key != "FontFile") {
                defect = "is in no format PDF allows";
            }

            if (defect is not null) {
                // Only fonts that draw something visible need an embedded program.
                if (use.Visible) {
                    AddViolation(PdfAConversionRefusalReason.FontNotEmbeddable, location,
                        "The embedded font program " + defect + ", so the font does not count as embedded.", use.Font);
                }
                return false;
            }
            if ((targetKey != key || targetSubtype is not null && GetName(program.Dictionary, "Subtype") != targetSubtype) &&
                Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                    "Filed the font program under /" + targetKey + (targetSubtype is null ? string.Empty : " with Subtype /" + targetSubtype) +
                    ", the entry for its format; the program is unchanged.", descriptor)) {
                if (!_subtypedFontPrograms.Contains(program.Dictionary)) {
                    if (targetSubtype is null) program.Dictionary.Items.Remove("Subtype");
                    else program.Dictionary.Items["Subtype"] = new PdfName(targetSubtype);
                } else if (targetSubtype is not null && GetName(program.Dictionary, "Subtype") != targetSubtype) {
                    // Another font reads the same program under a Subtype this font cannot use.
                    var dictionary = new PdfDictionary();
                    foreach (KeyValuePair<string, PdfObject> entry in program.Dictionary.Items) dictionary.Items[entry.Key] = entry.Value;
                    dictionary.Items["Subtype"] = new PdfName(targetSubtype);
                    program = new PdfStream(dictionary, program.Data);
                    value = AddObject(program);
                }
                descriptor.Items.Remove(key);
                descriptor.Items[targetKey] = value;
            }
            if (targetKey == "FontFile3") _subtypedFontPrograms.Add(program.Dictionary);
            if (data[0] == 0x80) return UnwrapPfbProgram(program, value, data, use, location);
            return true;
        }
        return false;
    }

    /// <summary>Type 1 programs are embedded without the segment headers of the PFB file format, with the segment lengths in the stream dictionary.</summary>
    private bool UnwrapPfbProgram(PdfStream program, PdfObject reference, byte[] data, FontUse use, string location) {
        byte[] unwrapped;
        int[] lengths;
        try {
            unwrapped = PdfType1FontConverter.StripPfbHeaders(data, out lengths);
        } catch (InvalidDataException exception) {
            if (use.Visible) {
                AddViolation(PdfAConversionRefusalReason.FontNotEmbeddable, location, "The embedded font program cannot be read: " + exception.Message, use.Font);
            }
            return false;
        }
        if (lengths[1] > 0 && !PdfType1FontConverter.IsUnambiguousBinarySection(unwrapped, lengths[0])) {
            if (use.Visible) {
                AddViolation(PdfAConversionRefusalReason.FontNotEmbeddable, location,
                    "The encrypted part of the embedded Type 1 font program starts with bytes the Type 1 format does not allow there, so it cannot be told apart from the text before it without the PFB segment headers, which PDF does not allow.", use.Font);
            }
            return false;
        }
        if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Removed the PFB segment headers around the Type 1 font program, which PDF does not allow; the program is unchanged.", program)) {
            for (int index = 0; index < lengths.Length; index++) {
                program.Dictionary.Items["Length" + (index + 1).ToString(CultureInfo.InvariantCulture)] = new PdfNumber(lengths[index]);
            }
            program.Dictionary.Items.Remove("DecodeParms");
            ReplaceStreamData(program, ObjectNumberOf(reference), PdfFlateEncoder.Compress(unwrapped, _cancellationToken), new PdfName("FlateDecode"));
        }
        return true;
    }

    /// <summary>A Type 3 code without a glyph procedure draws nothing, which PDF/A treats as a missing glyph.</summary>
    private void CheckType3Glyphs(FontUse use, string location) {
        string?[] names = BuildEmbeddedSimpleEncoding(use.Font, new string?[256]);
        PdfDictionary? procedures = ResolveDictionary(use.Font.Items.TryGetValue("CharProcs", out PdfObject? value) ? value : null);
        List<int> missing = use.Codes.Where(code => names[code] is null or ".notdef" || procedures is null ||
            !procedures.Items.TryGetValue(names[code]!, out PdfObject? procedure) || Resolve(procedure) is not PdfStream).ToList();
        if (missing.Count > 0) {
            AddViolation(PdfAConversionRefusalReason.FontGlyphMissing, location,
                "Code(s) " + FormatCodes(missing) + " have no glyph procedure in the Type 3 font, which PDF/A forbids.", use.Font);
        }
    }
}
