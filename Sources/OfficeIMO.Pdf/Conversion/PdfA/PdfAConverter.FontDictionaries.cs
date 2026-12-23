using System.Globalization;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    /// <summary>The highest supplement of its character collection each predefined CMap of ISO 32000 uses.</summary>
    private static readonly Dictionary<string, int> PredefinedCMapSupplements = new(StringComparer.Ordinal) {
        ["GB-EUC"] = 0, ["GBpc-EUC"] = 0, ["GBK-EUC"] = 2, ["GBKp-EUC"] = 2, ["GBK2K"] = 4, ["UniGB-UCS2"] = 4, ["UniGB-UTF16"] = 5,
        ["B5pc"] = 0, ["HKscs-B5"] = 3, ["ETen-B5"] = 0, ["ETenms-B5"] = 0, ["CNS-EUC"] = 0, ["UniCNS-UCS2"] = 3, ["UniCNS-UTF16"] = 4,
        ["83pv-RKSJ"] = 1, ["90ms-RKSJ"] = 2, ["90msp-RKSJ"] = 2, ["90pv-RKSJ"] = 1, ["Add-RKSJ"] = 1, ["EUC"] = 1, ["Ext-RKSJ"] = 2,
        ["UniJIS-UCS2"] = 4, ["UniJIS-UCS2-HW"] = 4, ["UniJIS-UTF16"] = 5,
        ["KSC-EUC"] = 0, ["KSCms-UHC"] = 1, ["KSCms-UHC-HW"] = 1, ["KSCpc-EUC"] = 0, ["UniKS-UCS2"] = 1, ["UniKS-UTF16"] = 2
    };

    private readonly Dictionary<PdfObject, PdfDictionary> _collectionsByCMap = new(ReferenceComparer.Instance);
    private readonly Dictionary<PdfObject, double> _type3GlyphWidths = new(ReferenceComparer.Instance);

    /// <summary>Writes the entries PDF/A requires in a simple or Type 3 font dictionary that readers do without.</summary>
    private void CompleteWidthRange(FontUse use, string location) {
        PdfDictionary font = use.Font;
        if (GetName(font, "Subtype") == "Type0") return;
        if (Resolve(font.Items.TryGetValue("Widths", out PdfObject? value) ? value : null) is not PdfArray { Items.Count: > 0 } widths) {
            // Only the standard 14 fonts have widths of their own.
            if (IsStandard14Name(GetName(font, "BaseFont"))) return;
            AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                "The font dictionary has no Widths, which PDF/A requires, and viewers do not agree on the widths of such a font.", font);
            return;
        }
        double? declaredFirst = ReadNumber(font, "FirstChar");
        int first = declaredFirst is double number ? (int)number : 0;
        // A code is one byte, so widths past code 255 are never used and readers reject a range that covers them.
        int last = Math.Min(first + widths.Items.Count - 1, 255);
        if (first < 0 || first > last) {
            AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                "The font dictionary's FirstChar is outside the one-byte codes its Widths can cover.", font);
            return;
        }
        if (last - first + 1 == widths.Items.Count && declaredFirst == first && ReadNumber(font, "LastChar") == last) return;
        if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Wrote the FirstChar and LastChar that the font's Widths cover, as PDF/A requires; the widths of its codes are unchanged.", font)) return;
        font.Items["FirstChar"] = new PdfNumber(first);
        font.Items["LastChar"] = new PdfNumber(last);
        if (last - first + 1 == widths.Items.Count) return;
        var covered = new PdfArray();
        for (int index = 0; index <= last - first; index++) covered.Items.Add(widths.Items[index]);
        font.Items["Widths"] = covered;
    }

    private static bool IsStandard14Name(string? name) => name is
        "Helvetica" or "Helvetica-Bold" or "Helvetica-Oblique" or "Helvetica-BoldOblique" or
        "Times-Roman" or "Times-Bold" or "Times-Italic" or "Times-BoldItalic" or
        "Courier" or "Courier-Bold" or "Courier-Oblique" or "Courier-BoldOblique" or "Symbol" or "ZapfDingbats";

    /// <summary>
    /// Viewers advance Type 3 text by the font's Widths, while PDF/A also compares them with the width each glyph procedure
    /// declares. A different declared width has no effect on the page, so it is corrected.
    /// </summary>
    private void CheckType3Widths(FontUse use, string location) {
        PdfDictionary font = use.Font;
        if (use.Codes.Count == 0 || ResolveDictionary(font.Items.TryGetValue("CharProcs", out PdfObject? value) ? value : null) is not PdfDictionary procedures) return;
        string?[] names = BuildEmbeddedSimpleEncoding(font, new string?[256]);
        double scale = Resolve(font.Items.TryGetValue("FontMatrix", out PdfObject? matrixValue) ? matrixValue : null) is PdfArray { Items.Count: > 0 } matrix &&
            Resolve(matrix.Items[0]) is PdfNumber horizontal ? Math.Abs(horizontal.Value) * 1000D : 1D;
        int first = (int)(ReadNumber(font, "FirstChar") ?? 0D);
        int count = Resolve(font.Items.TryGetValue("Widths", out PdfObject? widthsValue) ? widthsValue : null) is PdfArray widths ? widths.Items.Count : 0;
        int end = first + count;
        // Viewers that follow LastChar do not advance past the codes it covers, so widths beyond it do not count.
        if (ReadNumber(font, "LastChar") is double last && last >= first) count = Math.Min(count, (int)Math.Min(last, 255D) - first + 1);
        foreach (int code in use.Codes) {
            // Text that is not visible still moves what follows it, so covering its code with a width would move that too.
            if (code >= first + count && code < end) {
                AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                    "The Type 3 font uses code " + FormatCode(code) + " beyond its LastChar, and PDF/A requires LastChar to cover all of its widths.", font);
                return;
            }
            if (!use.VisibleCodes.Contains(code)) continue;
            if (names[code] is not string name || !procedures.Items.TryGetValue(name, out PdfObject? procedure) || Resolve(procedure) is not PdfStream glyph) continue;
            if (code < first || code >= first + count) {
                AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                    "The Type 3 font draws code " + FormatCode(code) + ", for which it has no width; PDF/A requires one.", font);
                return;
            }
            double expected = ExpectedWidth(font, null, code, 0, null) ?? 0D;
            if (!PdfContentStreamSequenceDecoder.TryDecode(new[] { glyph }, _objects, _document.ReadOptions.Limits, enforcePageContentLimit: false, out string content)) continue;
            PdfContentOperation? start = null;
            PdfContentStreamInterpreter.InterpretUntil(content, _document.ReadOptions.Limits.MaxContentOperations, operation => {
                start = operation;
                return false;
            });
            if (start is not { Name: "d0" or "d1" } metrics || metrics.Operands.Count < (metrics.Name == "d0" ? 2 : 6) || metrics.Operands.Any(static operand => operand is not double)) {
                AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                    "The Type 3 glyph procedure " + name + " does not start with its width (d0 or d1), which PDF/A requires.", font);
                return;
            }
            bool changed = _type3GlyphWidths.TryGetValue(glyph.Dictionary, out double written);
            double declared = changed ? written : (double)metrics.Operands[0];
            if (Math.Abs(declared - expected) * scale <= WidthTolerance) continue;
            if (changed) {
                AddViolation(PdfAConversionRefusalReason.FontMetricsMismatch, location,
                    "The Type 3 glyph procedure " + name + " is drawn with different widths, and PDF/A requires the one it declares.", font);
                return;
            }
            if (!Change(PdfAConversionChangeKind.StreamReencoded, location,
                    "Corrected the width a Type 3 glyph procedure declares to the one the font advances by; the page draws the same.", glyph)) continue;
            var text = new StringBuilder(content.Length + 16);
            text.Append(FormatContentNumber(expected));
            for (int index = 1; index < metrics.Operands.Count; index++) text.Append(' ').Append(FormatContentNumber((double)metrics.Operands[index]));
            text.Append(' ').Append(content, metrics.OperatorOffset, content.Length - metrics.OperatorOffset);
            _type3GlyphWidths.Add(glyph.Dictionary, expected);
            glyph.Dictionary.Items.Remove("DecodeParms");
            ReplaceStreamData(glyph, ObjectNumberOf(procedure), PdfFlateEncoder.Compress(PdfEncoding.Latin1GetBytes(text.ToString()), _cancellationToken), new PdfName("FlateDecode"));
        }
    }

    private static string FormatContentNumber(double value) => value.ToString("0.######", CultureInfo.InvariantCulture);

    /// <summary>
    /// PDF/A requires a composite font and its CMap to name the same character collection. Both only describe the font here,
    /// because its program is embedded, so the description is corrected.
    /// </summary>
    private void AlignCharacterCollection(FontUse use, PdfDictionary descendant, string location) {
        PdfObject? encoding = Resolve(use.Font.Items.TryGetValue("Encoding", out PdfObject? encodingValue) ? encodingValue : null);
        if (encoding is null or PdfName { Name: "Identity-H" or "Identity-V" }) return;
        PdfDictionary? collection = ResolveDictionary(descendant.Items.TryGetValue("CIDSystemInfo", out PdfObject? info) ? info : null);
        if (encoding is PdfName predefined) {
            if (!TryGetPredefinedSupplement(predefined.Name, out int supplement)) {
                AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                    "The composite font uses the CMap /" + predefined.Name + ", which is not one PDF predefines; PDF/A requires it to be embedded.", use.Font);
            } else if (collection is not null && !(ReadNumber(collection, "Supplement") <= supplement) &&
                Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                    "Corrected the character collection supplement of the font to the one its CMap uses, as PDF/A requires.", descendant)) {
                descendant.Items["CIDSystemInfo"] = CopyCollection(collection, supplement);
            }
            return;
        }
        if (encoding is not PdfStream cmap) return;
        if (!StreamDecoder.TryDecode(cmap, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects)) return;
        string? parent = Resolve(cmap.Dictionary.Items.TryGetValue("UseCMap", out PdfObject? used) ? used : null) switch {
            PdfName name => name.Name,
            PdfStream => string.Empty,
            _ => null
        };
        if (parent is not null && parent is not ("Identity-H" or "Identity-V") && !TryGetPredefinedSupplement(parent, out _)) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "The CMap of the composite font builds on another CMap that PDF does not predefine, which PDF/A forbids.", use.Font);
            return;
        }
        double declaredMode = ReadNumber(cmap.Dictionary, "WMode") ?? 0D;
        bool vertical = ResourceResolver.DeclaresVerticalWritingMode(data);
        if (vertical && declaredMode != 1D) {
            if (Change(PdfAConversionChangeKind.FontDescriptorUpdated, location, "Wrote the vertical writing mode of the CMap in its dictionary, as PDF/A requires.", cmap)) {
                cmap.Dictionary.Items["WMode"] = new PdfNumber(1);
            }
        } else if (!vertical && declaredMode != 0D) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "The CMap of the composite font is horizontal but its dictionary says vertical, and viewers do not agree on which one applies.", use.Font);
            return;
        }

        string? registry = collection is null ? null : TextOf(collection, "Registry");
        string? ordering = collection is null ? null : TextOf(collection, "Ordering");
        double? fontSupplement = collection is null ? null : ReadNumber(collection, "Supplement");
        if (registry is null || ordering is null || fontSupplement is null) {
            if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location, "Completed the character collection (CIDSystemInfo) of the font, which PDF/A requires.", descendant)) return;
            collection = new PdfDictionary();
            collection.Items["Registry"] = new PdfStringObj(registry ?? "Adobe");
            collection.Items["Ordering"] = new PdfStringObj(ordering ?? "Identity");
            collection.Items["Supplement"] = new PdfNumber(fontSupplement ?? 0D);
            descendant.Items["CIDSystemInfo"] = collection;
        }
        PdfDictionary? declared = ResolveDictionary(cmap.Dictionary.Items.TryGetValue("CIDSystemInfo", out PdfObject? declaredValue) ? declaredValue : null);
        if (declared is not null && TextOf(declared, "Registry") == TextOf(collection!, "Registry") && TextOf(declared, "Ordering") == TextOf(collection!, "Ordering") &&
            ReadNumber(collection!, "Supplement") <= ReadNumber(declared, "Supplement")) {
            if (!_collectionsByCMap.ContainsKey(cmap.Dictionary)) _collectionsByCMap.Add(cmap.Dictionary, collection!);
            return;
        }
        if (_collectionsByCMap.ContainsKey(cmap.Dictionary)) {
            AddViolation(PdfAConversionRefusalReason.FontEncodingNotCompliant, location,
                "Fonts of different character collections share one CMap, which PDF/A forbids.", use.Font);
            return;
        }
        if (!Change(PdfAConversionChangeKind.FontDescriptorUpdated, location,
                "Named the character collection of the font in the dictionary of its CMap, as PDF/A requires; the codes select the same glyphs.", cmap)) return;
        _collectionsByCMap.Add(cmap.Dictionary, collection!);
        cmap.Dictionary.Items["CIDSystemInfo"] = CopyCollection(collection!, ReadNumber(collection!, "Supplement") ?? 0D);
    }

    private static PdfDictionary CopyCollection(PdfDictionary collection, double supplement) {
        var copy = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in collection.Items) copy.Items[entry.Key] = entry.Value;
        copy.Items["Supplement"] = new PdfNumber(supplement);
        return copy;
    }

    private static bool TryGetPredefinedSupplement(string name, out int supplement) {
        supplement = 1;
        return name is "H" or "V" || name.Length > 2 && (name.EndsWith("-H", StringComparison.Ordinal) || name.EndsWith("-V", StringComparison.Ordinal)) &&
            PredefinedCMapSupplements.TryGetValue(name.Substring(0, name.Length - 2), out supplement);
    }
}
