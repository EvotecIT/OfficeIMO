using System.Runtime.CompilerServices;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal static partial class PdfFormFiller {
    private static readonly ConditionalWeakTable<PdfDictionary, SimpleFontCodes> SimpleFonts = new();

    /// <summary>
    /// The texts to choose a font for: what the field shows, and for a field with one line the same without the spaces
    /// that stand for its line breaks, so that a font without a space still draws the rest.
    /// </summary>
    private static string[] GetDisplayValueCandidates(string value, PdfFormFieldStyle style) {
        string shown = PdfAcroFormDictionaryBuilder.GetTextFieldAppearanceDisplayValue(value, style);
        string joined = style.IsMultiline || style.IsPassword ? shown : PdfAcroFormDictionaryBuilder.ReplaceLineBreaks(value, string.Empty);
        return shown == joined ? new[] { shown } : new[] { shown, joined };
    }

    /// <summary>
    /// Chooses a font the form brings, in the same order for display, filling and appended updates: the one the field names,
    /// then any composite font that can write the text. <paramref name="displayValue"/> is the text the plan was made for.
    /// With <paramref name="drawsCells"/> the font has to write each character on its own.
    /// </summary>
    private static bool TryCreateFormFontPlan(Dictionary<int, PdfIndirectObject> objects, string? defaultAppearance, string[] candidates,
        out string displayValue, out TextAppearanceFontPlan? fontPlan, bool addsObjects, ref int nextObjectNumber, int maximumDecodedBytes,
        bool compositeOnly, bool drawsCells, CancellationToken cancellationToken, params PdfDictionary?[] resources) {
        foreach (string candidate in candidates) {
            displayValue = candidate;
            if (TryCreateSelectedFontPlan(objects, defaultAppearance, Drawn(candidate), out fontPlan, addsObjects, ref nextObjectNumber,
                    maximumDecodedBytes, compositeOnly, cancellationToken, resources)) return true;
        }
        foreach (string candidate in candidates) {
            displayValue = candidate;
            foreach (PdfDictionary source in EnumerateCandidateTextAppearanceResources(resources)) {
                if (TryCreateInheritedTextAppearanceFontPlan(objects, source, Drawn(candidate), out fontPlan, maximumDecodedBytes, cancellationToken)) return true;
            }
        }
        displayValue = candidates[0];
        fontPlan = null;
        return false;

        string Drawn(string text) => drawsCells ? PdfAcroFormDictionaryBuilder.SeparateCharacters(text) : text;
    }

    /// <summary>Uses the font a default appearance names, with its own codes and widths, when it can write the text.</summary>
    private static bool TryCreateSelectedFontPlan(Dictionary<int, PdfIndirectObject> objects, string? defaultAppearance, string displayValue,
        out TextAppearanceFontPlan? fontPlan, bool addsObjects, ref int nextObjectNumber, int maximumDecodedBytes, bool compositeOnly, CancellationToken cancellationToken, params PdfDictionary?[] resourceCandidates) {
        fontPlan = null;
        if (!PdfDefaultAppearanceParser.TryReadFontResourceName(defaultAppearance, out string name)) return false;
        PdfObject? fontObject = null;
        foreach (PdfDictionary resources in EnumerateCandidateTextAppearanceResources(resourceCandidates)) {
            if (ResolveDictionary(objects, resources.Items.TryGetValue("Font", out PdfObject? fontsObject) ? fontsObject : null) is PdfDictionary fonts &&
                fonts.Items.TryGetValue(name, out fontObject)) break;
        }
        if (ResolveDictionary(objects, fontObject)?.Get<PdfName>("Subtype")?.Name == "Type0") {
            return TryCreateInheritedTextAppearanceFontPlan(objects, name, fontObject!, displayValue, out fontPlan, maximumDecodedBytes, cancellationToken);
        }
        if (compositeOnly) return false;
        bool storesFont = addsObjects && fontObject == null;
        if (fontObject == null && ResourceResolver.TryGetStandardMetrics(name, out PdfStandardFont standardFont)) {
            fontObject = PdfStandardFontDictionaryBuilder.BuildStandardType1FontDictionary(standardFont);
        }
        if (ResolveDictionary(objects, fontObject) is not PdfDictionary font || font.Get<PdfName>("Subtype")?.Name is not ("Type1" or "TrueType" or "MMType1")) return false;

        var appearanceFonts = new PdfDictionary();
        appearanceFonts.Items[name] = fontObject!;
        var appearanceResources = new PdfDictionary();
        appearanceResources.Items["Font"] = appearanceFonts;
        SimpleFontCodes codes = SimpleFonts.GetValue(font, _ => SimpleFontCodes.Read(objects, appearanceResources, name, maximumDecodedBytes, cancellationToken));
        foreach (char character in displayValue) {
            // Only wrapped text and list rows have line breaks here, and those are drawn line by line.
            if (character is not ('\r' or '\n') && !codes.Contains(character)) return false;
        }
        if (storesFont) {
            int fontObjectNumber = nextObjectNumber++;
            objects[fontObjectNumber] = new PdfIndirectObject(fontObjectNumber, 0, font);
            appearanceFonts.Items[name] = new PdfReference(fontObjectNumber, 0);
        }
        fontPlan = new TextAppearanceFontPlan(name, appearanceResources, null, codes.Encode, codes.Measure, encodeTextSegments: null, materialize: null);
        return true;
    }

    /// <summary>The character each code of a single-byte font paints, and its width.</summary>
    private sealed class SimpleFontCodes {
        private readonly Dictionary<char, (byte Code, double Width)> _codes = new();

        internal bool Contains(char character) => _codes.ContainsKey(character);

        internal string? Encode(string text) {
            var bytes = new List<byte>(text.Length);
            foreach (char character in text) {
                if (!_codes.TryGetValue(character, out var entry)) return null;
                bytes.Add(entry.Code);
            }
            return PdfSyntaxEscaper.HexString(bytes.ToArray()).Trim('<', '>');
        }

        internal double Measure(string text, double fontSize) {
            double width = 0D;
            foreach (char character in text) {
                if (_codes.TryGetValue(character, out var entry)) width += entry.Width;
            }
            return width * fontSize / 1000D;
        }

        internal static SimpleFontCodes Read(Dictionary<int, PdfIndirectObject> objects, PdfDictionary resources, string name,
            int maximumDecodedBytes, CancellationToken cancellationToken) {
            PdfFontResource? font = null;
            if (!ResourceResolver.GetFontWidthProvidersForResources(resources, objects, (resourceName, dictionary, sourceObjects) =>
                    font = ResourceResolver.CreateFontResource(resourceName, dictionary, sourceObjects,
                        stream => StreamDecoder.Decode(stream, sourceObjects, maximumDecodedBytes, cancellationToken)))
                    .TryGetValue(name, out Func<byte[], double>? measure) || font == null) return new SimpleFontCodes();
            // A code can stand for a long text, which only means that it writes no single character.
            Func<byte[], string> decode = ResourceResolver.BuildDecoderForFont(font, int.MaxValue);
            var result = new SimpleFontCodes();
            for (int code = 0; code < 256; code++) {
                byte[] bytes = { (byte)code };
                string text = decode(bytes);
                // A subset gives the codes it has no glyph for no width.
                if (text.Length != 1 || text[0] < ' ' || measure(bytes) is not (> 0D and var width)) continue;
                // Several codes can paint one character; the usual one keeps the text readable elsewhere.
                if (!result._codes.ContainsKey(text[0]) || PdfWinAnsiEncoding.Decode((byte)code) == text[0]) result._codes[text[0]] = ((byte)code, width);
            }
            return result;
        }
    }
}
