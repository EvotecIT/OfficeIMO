using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    internal bool HasNamedFontData(PdfNamedFontFace face) => TryGetNamedFontData(face, out _, out _);

    /// <summary>
    /// Tells whether the writer can embed this font file. A partial file, such as an instance of a variable
    /// font, exists only as a subset, so its license must also permit subsetting.
    /// </summary>
    internal static bool CanEmbedPlacedFont(byte[] data, bool isPartial) {
        try {
            if (IsOpenTypeCffFontData(data)) return !(PdfFontProgramCache.GetOpenTypeCff(data, null).SubsettingForbidden && isPartial);
            return !(PdfFontProgramCache.GetTrueType(data, null).SubsettingForbidden && isPartial);
        } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
            return false;
        }
    }

    /// <summary>
    /// Finds a registered named face with these font bytes, or a standard-slot font whose array a new family can
    /// share so that the document stores the font file once.
    /// </summary>
    internal bool TryFindEmbeddedFontData(byte[] data, out PdfNamedFontFace? face, out byte[]? shared) {
        face = null;
        shared = null;
        bool Same(byte[]? candidate) => candidate != null
            && (ReferenceEquals(candidate, data) || candidate.Length == data.Length && candidate.AsSpan().SequenceEqual(data));
        if (_namedFontFamilies != null) {
            foreach (KeyValuePair<string, PdfEmbeddedFontFamily> entry in _namedFontFamilies.OrderBy(static entry => entry.Key, StringComparer.Ordinal)) {
                PdfEmbeddedFontFamily family = entry.Value;
                (bool Bold, bool Italic)? style = Same(family.RegularSnapshot) ? (false, false)
                    : Same(family.BoldSnapshot) ? (true, false)
                    : Same(family.ItalicSnapshot) ? (false, true)
                    : Same(family.BoldItalicSnapshot) ? (true, true) : null;
                if (style == null) continue;
                face = new PdfNamedFontFace(entry.Key, family.FamilyName, style.Value.Bold, style.Value.Italic);
                return true;
            }
        }
        if (_embeddedFonts != null) shared = _embeddedFonts.Values.Select(static font => font.DataSnapshot).FirstOrDefault(Same);
        return shared != null;
    }
}
