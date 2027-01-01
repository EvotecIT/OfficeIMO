using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class ResourceResolver {
    /// <summary>Describes the decoder branch after a complete font text run decoded successfully.</summary>
    internal static PdfTextDecodingEvidence GetDecodingEvidence(PdfFontResource font, byte[] bytes,
        Action? cancellationCheck, bool preferToUnicode = true, bool useWinAnsiFallback = true) {
        cancellationCheck?.Invoke();
        PdfTextDecodingSource source;
        int unmapped = 0;
        if (HasCompositeTextSources(font)) {
            source = GetCompositeTextSource(font, bytes, preferToUnicode, cancellationCheck, out unmapped);
        } else if (preferToUnicode && font.HasToUnicode && font.CMap is not null) {
            source = PdfTextDecodingSource.ToUnicode;
            unmapped = font.CMap.CountUnmappedCodeBytes(bytes, cancellationCheck);
            if (unmapped > 0 && font.CMap.MaxCodeBytes == 1 && font.FontSubtype != "Type0") {
                unmapped = 0;
                foreach (byte code in bytes) {
                    if (!font.CMap.TryMapCode(new[] { code }, 0, 1, out _) && GetSimpleEncodingText(font, code) == null) unmapped++;
                }
            }
        } else if (UsesNamedCompositeEncoding(font) && (!preferToUnicode || !font.HasToUnicode) && font.PredefinedCMap is not null) {
            source = PdfTextDecodingSource.PredefinedCMap;
        } else if (UsesNamedCompositeEncoding(font)) {
            source = PdfTextDecodingSource.Unmappable;
        } else if (font.HasBuiltinEncoding) {
            source = PdfTextDecodingSource.FontEncoding;
            string?[]? values = null;
            foreach (byte code in bytes) {
                cancellationCheck?.Invoke();
                if (font.Differences?.TryGetValue(code, out string? difference) == true) {
                    continue;
                }
                values ??= GetBuiltinEncodingValues(font);
                if (values[code] == null) source = PdfTextDecodingSource.WinAnsiFallback;
            }
        } else if (font.Encoding is "StandardEncoding" or "MacRomanEncoding" ||
            font.HasDeclaredEncoding && font.Encoding == "WinAnsiEncoding") {
            source = PdfTextDecodingSource.FontEncoding;
        } else {
            source = PdfTextDecodingSource.WinAnsiFallback;
        }
        if (source == PdfTextDecodingSource.WinAnsiFallback && font.Differences is { Count: > 0 } differences) {
            bool allSuppliedByDifferences = true;
            foreach (byte code in bytes) {
                cancellationCheck?.Invoke();
                if (!differences.ContainsKey(code)) { allSuppliedByDifferences = false; break; }
            }
            if (allSuppliedByDifferences) source = PdfTextDecodingSource.FontEncoding;
        }
        if (!useWinAnsiFallback && (source == PdfTextDecodingSource.WinAnsiFallback || unmapped > 0)) {
            source = PdfTextDecodingSource.Unmappable;
        }
        bool numbersGlyphs = source == PdfTextDecodingSource.WinAnsiFallback && NumbersItsGlyphs(font);
        if (numbersGlyphs && font.Differences is { Count: > 0 } named) {
            // The codes that the document names itself keep their characters.
            foreach (byte code in bytes) if (!named.ContainsKey(code)) unmapped++;
        }
        // Identity maps select CIDs. Their numeric values are not Unicode when
        // neither ToUnicode nor another supported character map supplied text.
        PdfFontInspectionDiagnosticCode? failureCode = source == PdfTextDecodingSource.WinAnsiFallback &&
            (font.FontSubtype == "Type0" && font.Encoding is "Identity-H" or "Identity-V" || numbersGlyphs)
                ? PdfFontInspectionDiagnosticCode.UnmappableText : null;
        // Without unmapped bytes the evidence depends only on the font and the source, so text runs
        // of one font share an immutable instance instead of allocating one per span.
        if (unmapped == 0) {
            PdfTextDecodingEvidence?[] cache = font.DecodingEvidenceBySource ??= new PdfTextDecodingEvidence?[DecodingEvidenceSourceSlots];
            int slot = (int)source;
            if (slot >= 0 && slot < cache.Length) {
                return cache[slot] ??= CreateDecodingEvidence(font, source, unmapped, failureCode);
            }
        }
        return CreateDecodingEvidence(font, source, unmapped, failureCode);
    }

    /// <summary>
    /// Whether an embedded font numbers its glyphs instead of naming characters, and most of the numbers are no printable
    /// ASCII. The codes of such a font, as old fonts for Arabic have them, are no Western letters.
    /// </summary>
    private static bool NumbersItsGlyphs(PdfFontResource font) => font.HasBuiltinEncoding && (font.NumbersItsGlyphs ??= Evaluate(font));

    private static bool Evaluate(PdfFontResource font) {
        if (font.BuiltinEncoding is not { } names) return false;
        string?[] values = GetBuiltinEncodingValues(font);
        int numbered = 0, printable = 0;
        for (int code = 0; code < names.Length; code++) {
            if (names[code] is not { Length: > 0 } name || name == ".notdef") continue;
            if (values[code] != null || !char.IsDigit(name[name.Length - 1]) && !name.EndsWith(code.ToString("x2", CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase)) return false;
            numbered++;
            if (code is > 0x20 and < 0x7F) printable++;
        }
        return numbered > 0 && printable * 2 < numbered;
    }

    private const int DecodingEvidenceSourceSlots = 16;

    private static PdfTextDecodingEvidence CreateDecodingEvidence(PdfFontResource font, PdfTextDecodingSource source,
        int unmapped, PdfFontInspectionDiagnosticCode? failureCode) =>
        new PdfTextDecodingEvidence(source, font.Encoding, font.HasToUnicode,
            (source is PdfTextDecodingSource.FontEncoding or PdfTextDecodingSource.WinAnsiFallback) && font.Differences is { Count: > 0 }, unmapped, failureCode: failureCode);
}
