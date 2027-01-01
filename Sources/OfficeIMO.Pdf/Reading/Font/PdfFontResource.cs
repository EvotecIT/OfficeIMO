using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Pdf;

#pragma warning disable CA1850 // Static HashData is unavailable on netstandard2.0 and net472.

internal sealed partial class PdfFontResource {
    // Shared immutable decoding evidence for runs without unmapped bytes, indexed by source.
    internal PdfTextDecodingEvidence?[]? DecodingEvidenceBySource;
    internal bool? NumbersItsGlyphs;
    public string ResourceName { get; }
    public string BaseFont { get; }
    public string Encoding { get; }
    internal bool HasDeclaredEncoding { get; }
    public string FontSubtype { get; }
    public string? EmbeddedProgramSubtype { get; }
    public bool HasToUnicode { get; }
    public bool IsVerticalWriting { get; }
    /// <summary>The glyph advances and origins of a composite font written in columns.</summary>
    internal PdfVerticalMetrics? VerticalMetrics { get; set; }

    /// <summary>The glyph one code of a composite font selects, or null when it selects none.</summary>
    internal int? GetPaintedCid(byte[] code) => PredefinedCMap is { } mapping
        ? mapping.Value.TryGetPaintedCid(code, 0, code.Length, out int cid) ? cid : null
        : code.Length == 2 ? (code[0] << 8) | code[1] : null;
    public ToUnicodeCMap? CMap { get; }
    internal Lazy<PdfPredefinedCMap>? PredefinedCMap { get; }
    /// <summary>CID text from the descendant's Adobe collection or the embedded program, for codes ToUnicode does not map.</summary>
    /// <remarks>Whether a fallback exists can depend on the embedded program, which is then decoded on first read.</remarks>
    internal PdfCidTextFallback? CidTextFallback => _deferredCidTextFallback is { } deferred ? deferred.Value : _cidTextFallback;
    /// <summary>The fallback known so far, without decoding the embedded program to find out whether there is one.</summary>
    internal PdfCidTextFallback? KnownCidTextFallback =>
        _deferredCidTextFallback is { } deferred ? deferred.IsValueCreated ? deferred.Value : null : _cidTextFallback;
    /// <summary>True while finding out whether there is a fallback would still decode the embedded program.</summary>
    internal bool HasPendingCidTextFallback => _deferredCidTextFallback is { IsValueCreated: false };
    private PdfCidTextFallback? _cidTextFallback;
    private Lazy<PdfCidTextFallback?>? _deferredCidTextFallback;
    /// <summary>True when ToUnicode names Identity-H or Identity-V: each code is its own UTF-16 value.</summary>
    internal bool HasIdentityToUnicode { get; private set; }
    internal void SetCompositeTextSources(PdfCidTextFallback? fallback, bool identityToUnicode) {
        _cidTextFallback = fallback;
        _deferredCidTextFallback = null;
        HasIdentityToUnicode = identityToUnicode;
    }

    internal void SetCompositeTextSources(Func<PdfCidTextFallback?> fallback, bool identityToUnicode) {
        _cidTextFallback = null;
        _deferredCidTextFallback = new Lazy<PdfCidTextFallback?>(fallback, LazyThreadSafetyMode.ExecutionAndPublication);
        HasIdentityToUnicode = identityToUnicode;
    }

    /// <summary>Byte length of the composite code at <paramref name="offset"/>; two bytes unless a predefined CMap says otherwise.</summary>
    internal int GetCompositeCodeLength(byte[] bytes, int offset) => PredefinedCMap?.Value.GetCodeLength(bytes, offset) ?? 2;

    /// <summary>True when the bytes divide into complete composite codes.</summary>
    internal bool HasCompleteCompositeCodes(byte[] bytes, int offset, int count) =>
        PredefinedCMap?.Value.HasCompleteCodes(bytes, offset, count) ?? (count & 1) == 0;
    public IReadOnlyDictionary<int, string>? Differences { get; }
    private readonly byte[]? _embeddedTrueTypeFont;
    // An embedded program that is decoded when first read. Only one of the two fields is set.
    private readonly PdfEmbeddedTrueTypeProgramSource? _embeddedTrueTypeFontSource;
    public byte[]? EmbeddedTrueTypeFont => ResolvedOnRead is PdfFontResource resolved ? resolved.EmbeddedTrueTypeFont : RawEmbeddedTrueTypeFont;
    private byte[]? OwnEmbeddedTrueTypeFont => _embeddedTrueTypeFont ?? _embeddedTrueTypeFontSource?.LoadingProgram;
    /// <summary>The embedded program known so far, without building a drawing program that resolves on read.</summary>
    internal byte[]? RawEmbeddedTrueTypeFont => OwnEmbeddedTrueTypeFont ?? RetainedDrawingResource?.OwnEmbeddedTrueTypeFont;
    /// <summary>Copies an embedded program that is still encoded out of its document, so this font can outlive it.</summary>
    internal void DetachEmbeddedProgram() => _embeddedTrueTypeFontSource?.Detach();
    /// <summary>The encoded copy of an embedded program that is not decoded yet, for retention accounting.</summary>
    internal long PendingEmbeddedProgramBytes => _embeddedTrueTypeFontSource?.PendingEncodedBytes ?? 0;
    /// <summary>
    /// The program decoded so far, including a CIDFontType2 program that does not load on its own and is kept for
    /// composite text, for retention accounting; this never decodes it.
    /// </summary>
    internal byte[]? DecodedEmbeddedProgram => _embeddedTrueTypeFont ?? _embeddedTrueTypeFontSource?.DecodedAnyProgram;
    /// <summary>Reports when a program deferred until first read is decoded, whichever reader decodes it.</summary>
    internal void ObserveEmbeddedProgramDecoded(Action decoded) => _embeddedTrueTypeFontSource?.ObserveDecoded(decoded);
    /// <summary>The embedded program already decoded, for retention accounting; this never decodes it.</summary>
    internal byte[]? DecodedEmbeddedTrueTypeFont =>
        _embeddedTrueTypeFont ?? _embeddedTrueTypeFontSource?.DecodedLoadingProgram ??
        RetainedDrawingResource?._embeddedTrueTypeFont ?? RetainedDrawingResource?._embeddedTrueTypeFontSource?.DecodedLoadingProgram;
    // The family identity hashes the embedded program. A font that receives a drawing program is replaced by a
    // copy with its own identity, so each resource hashes its program only when the family is first read.
    private static readonly string DrawingFontFamilyNotCreated = new string('?', 1);
    private string? _drawingFontFamily;
    private readonly byte[]? _drawingFontFamilyProgramData;
    private readonly PdfEmbeddedTrueTypeProgramSource? _drawingFontFamilyProgramSource;
    private readonly PdfDrawingFontProgram? _drawingFontFamilyProgram;
    private string? OwnDrawingFontFamily {
        get {
            string? family = Volatile.Read(ref _drawingFontFamily);
            if (!ReferenceEquals(family, DrawingFontFamilyNotCreated)) return family;
            // A program that turns out not to load has no family, as when it was never embedded.
            family = CreateDrawingFontFamily(BaseFont,
                _drawingFontFamilyProgramData ?? _drawingFontFamilyProgramSource?.LoadingProgram, _drawingFontFamilyProgram);
            Volatile.Write(ref _drawingFontFamily, family);
            return family;
        }
    }
    public string? DrawingFontFamily => ResolvedOnRead is PdfFontResource resolved
        ? resolved.DrawingFontFamily
        : OwnDrawingFontFamily ?? RetainedDrawingResource?.OwnDrawingFontFamily;
    public int? FontWeight { get; }
    public int? FontDescriptorFlags { get; }
    internal bool IsSymbolicSubstitute { get; }
    public bool IsBold => PdfFontStyleEvidence.IsBold(BaseFont, FontWeight);
    public bool IsItalic => PdfFontStyleEvidence.IsItalic(BaseFont, FontDescriptorFlags);
    internal PdfType3FontResource? Type3 { get; }
    /// <summary>
    /// Lazily built CID width table, shared by every alias of this font so that each text pass does
    /// not rebuild it from the /W array.
    /// </summary>
    internal sealed class CidWidthSlot {
        internal object? Value;
        internal bool IsBuilt;
    }
    internal CidWidthSlot CidWidths { get; }
    public PdfFontResource(
        string resourceName,
        string baseFont,
        string encoding,
        bool hasToUnicode,
        ToUnicodeCMap? cmap = null,
        IReadOnlyDictionary<int, string>? differences = null,
        byte[]? embeddedTrueTypeFont = null,
        string? fontSubtype = null,
        string? embeddedProgramSubtype = null,
        PdfType3FontResource? type3 = null,
        bool isVerticalWriting = false,
        int? fontWeight = null,
        int? fontDescriptorFlags = null,
        Lazy<PdfPredefinedCMap>? predefinedCMap = null,
        bool hasDeclaredEncoding = false,
        PdfEmbeddedTrueTypeProgramSource? embeddedTrueTypeFontSource = null) {
        ResourceName = resourceName;
        BaseFont = baseFont;
        Encoding = encoding;
        HasDeclaredEncoding = hasDeclaredEncoding;
        FontSubtype = fontSubtype ?? string.Empty;
        EmbeddedProgramSubtype = embeddedProgramSubtype;
        Type3 = type3;
        HasToUnicode = hasToUnicode;
        IsVerticalWriting = isVerticalWriting;
        CMap = cmap;
        PredefinedCMap = predefinedCMap;
        Differences = differences;
        _embeddedTrueTypeFont = embeddedTrueTypeFont;
        _embeddedTrueTypeFontSource = embeddedTrueTypeFont == null ? embeddedTrueTypeFontSource : null;
        _drawingFontFamily = embeddedTrueTypeFont == null && _embeddedTrueTypeFontSource == null ? null : DrawingFontFamilyNotCreated;
        _drawingFontFamilyProgramData = embeddedTrueTypeFont;
        _drawingFontFamilyProgramSource = _embeddedTrueTypeFontSource;
        FontWeight = fontWeight;
        FontDescriptorFlags = fontDescriptorFlags;
        IsSymbolicSubstitute = DetectSymbolicSubstitute(baseFont, fontDescriptorFlags);
        CidWidths = new CidWidthSlot();
    }

    // Copies read the source's fields as they are, so naming an alias or deferring drawing work never builds
    // a drawing program or hashes a family that resolves on read.
    internal PdfFontResource(string resourceName, PdfFontResource source, PdfDrawingFontProgram? drawingProgram = null, PdfType3FontResource? type3 = null) {
        byte[]? embeddedTrueTypeFont = drawingProgram?.Program;
        _drawingProgram = drawingProgram ?? source.RawDrawingProgram;
        _deferredDrawing = drawingProgram == null ? source._deferredDrawing : null;
        _builtinEncoding = source._builtinEncoding;
        ResourceName = resourceName;
        BaseFont = source.BaseFont;
        Encoding = source.Encoding;
        HasDeclaredEncoding = source.HasDeclaredEncoding;
        FontSubtype = source.FontSubtype;
        EmbeddedProgramSubtype = source.EmbeddedProgramSubtype;
        HasToUnicode = source.HasToUnicode;
        IsVerticalWriting = source.IsVerticalWriting;
        VerticalMetrics = source.VerticalMetrics;
        CMap = source.CMap;
        PredefinedCMap = source.PredefinedCMap;
        _cidTextFallback = source._cidTextFallback;
        _deferredCidTextFallback = source._deferredCidTextFallback;
        HasIdentityToUnicode = source.HasIdentityToUnicode;
        Differences = source.Differences;
        if (embeddedTrueTypeFont != null) {
            _embeddedTrueTypeFont = embeddedTrueTypeFont;
        } else if (source._embeddedTrueTypeFont != null || source._embeddedTrueTypeFontSource == null) {
            _embeddedTrueTypeFont = source.RawEmbeddedTrueTypeFont;
        } else {
            // The copy shares the undecoded program and, through the shared deferred drawing, its retained resource,
            // so it reads what the source reads without decoding anything now.
            _embeddedTrueTypeFontSource = source._embeddedTrueTypeFontSource;
        }
        if (embeddedTrueTypeFont == null) {
            string? sourceFamily = Volatile.Read(ref source._drawingFontFamily);
            if (ReferenceEquals(sourceFamily, DrawingFontFamilyNotCreated)) {
                // The same inputs produce the same family, so the copy hashes them only if it is read.
                _drawingFontFamily = DrawingFontFamilyNotCreated;
                _drawingFontFamilyProgramData = source._drawingFontFamilyProgramData;
                _drawingFontFamilyProgramSource = source._drawingFontFamilyProgramSource;
                _drawingFontFamilyProgram = source._drawingFontFamilyProgram;
            } else {
                _drawingFontFamily = sourceFamily ?? source.RetainedDrawingResource?.OwnDrawingFontFamily;
            }
        } else {
            _drawingFontFamily = DrawingFontFamilyNotCreated;
            _drawingFontFamilyProgramData = embeddedTrueTypeFont;
            _drawingFontFamilyProgram = drawingProgram;
        }
        FontWeight = source.FontWeight;
        FontDescriptorFlags = source.FontDescriptorFlags;
        IsSymbolicSubstitute = source.IsSymbolicSubstitute;
        Type3 = type3 ?? source.Type3;
        CidWidths = source.CidWidths;
    }

    private static bool DetectSymbolicSubstitute(string baseFont, int? descriptorFlags) {
        return descriptorFlags is int flags && (flags & 4) != 0 || IsSymbolName(baseFont);
    }

    /// <summary>True when the font is named like one of the common pictorial fonts, whose codes are not letters.</summary>
    internal bool HasSymbolName => IsSymbolName(BaseFont);

    private static bool IsSymbolName(string baseFont) {
        int subsetSeparator = baseFont.IndexOf('+');
        int offset = subsetSeparator >= 0 ? subsetSeparator + 1 : 0;
        return HasPrefix("Symbol") || HasPrefix("ZapfDingbats") ||
            HasPrefix("Wingdings") || HasPrefix("Webdings");

        bool HasPrefix(string name) => baseFont.Length - offset >= name.Length &&
            string.Compare(baseFont, offset, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) == 0;
    }

    internal PdfFontResource WithResourceName(string resourceName) =>
        string.Equals(ResourceName, resourceName, StringComparison.Ordinal)
            ? this
            : new PdfFontResource(resourceName, this);

    /// <summary>Synthesized drawing program and mappings when the embedded program needed a Unicode cmap.</summary>
    private readonly PdfDrawingFontProgram? _drawingProgram;
    internal PdfDrawingFontProgram? DrawingProgram => ResolvedOnRead is PdfFontResource resolved ? resolved.DrawingProgram : RawDrawingProgram;
    /// <summary>The drawing program known so far, without building one that resolves on read.</summary>
    internal PdfDrawingFontProgram? RawDrawingProgram => _drawingProgram ?? RetainedDrawingResource?._drawingProgram;

    /// <summary>Returns this resource with a drawing-ready embedded TrueType program.</summary>
    internal PdfFontResource WithDrawingProgram(PdfDrawingFontProgram drawingProgram) =>
        new PdfFontResource(ResourceName, this, drawingProgram);

    private static byte[] Sha256(byte[] data) {
#if NET5_0_OR_GREATER
        return SHA256.HashData(data);
#else
        using SHA256 sha256 = SHA256.Create();
        return sha256.ComputeHash(data);
#endif
    }

    // Embedded programs with the same PDF base name can differ between page and annotation resources.
    private static string? CreateDrawingFontFamily(string baseFont, byte[]? fontData, PdfDrawingFontProgram? drawingProgram = null) {
        if (fontData == null) return null;
        byte[] hash = Sha256(fontData);
        if (drawingProgram != null) {
            // A rebuilt Unicode cmap can omit duplicate or cluster mappings. Keep the full PDF code
            // map in the face identity, including CID entries above the one-byte simple-font range.
            byte[]? cidMap = drawingProgram.CidToGlyphMap;
            var identity = new byte[hash.Length + 1 + (cidMap?.Length ?? 256 * 2)];
            Buffer.BlockCopy(hash, 0, identity, 0, hash.Length);
            identity[hash.Length] = cidMap == null ? (byte)0 : (byte)1;
            if (cidMap != null) {
                Buffer.BlockCopy(cidMap, 0, identity, hash.Length + 1, cidMap.Length);
            } else {
                for (int code = 0; code < 256; code++) {
                    int glyph = drawingProgram.GlyphForCode(code);
                    identity[hash.Length + 1 + code * 2] = (byte)(glyph >> 8);
                    identity[hash.Length + 1 + code * 2 + 1] = (byte)glyph;
                }
            }
            // Resources sharing a program but not an encoding CMap must not share painted-glyph mappings.
            if (drawingProgram.CodeMap != null) {
                byte[] codeMap = System.Text.Encoding.ASCII.GetBytes(drawingProgram.CodeMap.Identity);
                Array.Resize(ref identity, identity.Length + codeMap.Length);
                Buffer.BlockCopy(codeMap, 0, identity, identity.Length - codeMap.Length, codeMap.Length);
            }
            hash = Sha256(identity);
        }
        // Font-family parsing limits each candidate to 256 characters. Keep the digest within
        // that bound so a long PDF BaseFont cannot truncate the identity used to load this face.
        const int digestLength = 24;
        const int maximumFamilyLength = 256;
        string name = string.IsNullOrWhiteSpace(baseFont) ? "PDF embedded font" : baseFont;
        var family = new StringBuilder(name.Substring(0, Math.Min(name.Length, maximumFamilyLength - digestLength - 1)));
        family.Append('-');
        // Drawing family names are parsed as CSS-style family lists. PDF names such as "Arial,Bold"
        // must stay one family, so replace list separators, quotes and escapes.
        family.Replace(',', '-').Replace('"', '-').Replace('\'', '-').Replace('\\', '-');
        for (int i = 0; i < 12; i++) family.Append(hash[i].ToString("x2", CultureInfo.InvariantCulture));
        return family.ToString();
    }

}
