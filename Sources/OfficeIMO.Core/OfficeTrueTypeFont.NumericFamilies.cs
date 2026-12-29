namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont {
    private static readonly Dictionary<string, IReadOnlyList<FontFamilyResolution>> NumericFamilyCache = new(StringComparer.OrdinalIgnoreCase);
    private readonly OfficeFontFaceDescriptor _faceDescriptor;

    /// <summary>Face attributes declared by the font's OS/2 and head tables.</summary>
    public OfficeFontFaceDescriptor FaceDescriptor => _faceDescriptor;

    /// <summary>Resolves an installed family using the same numeric face ordering as document-scoped fonts.</summary>
    /// <param name="families">CSS/Office-style font-family fallback list.</param>
    /// <param name="descriptor">Requested weight, width and slope.</param>
    /// <param name="text">Text the face must cover, or <see langword="null"/> to accept any face.</param>
    /// <param name="font">The resolved face, when one was found.</param>
    /// <param name="resolvedStyle">The style of the resolved face.</param>
    /// <returns><see langword="true"/> when an installed face was found.</returns>
    public static bool TryLoadFontFamilyForText(string? families, OfficeFontFaceDescriptor descriptor,
        string? text,
#if NETCOREAPP3_0_OR_GREATER
                [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
                out OfficeTrueTypeFont? font, out OfficeFontStyle resolvedStyle) {
        font = LoadFontFamilyForTextOrNull(families, descriptor, text, out resolvedStyle, CancellationToken.None);
        return font != null;
    }

    internal static OfficeTrueTypeFont? LoadFontFamilyForTextOrNull(string? families, OfficeFontFaceDescriptor descriptor,
        string? text, out OfficeFontStyle resolvedStyle, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        resolvedStyle = OfficeFontStyle.Regular;
        if (string.IsNullOrWhiteSpace(families)) return LoadDefaultOrNull();
        OfficeTrueTypeFont? synthesisCandidate = null;
        foreach (string family in ExpandFontFamilyFallbacks(families!)) {
            foreach (FontFamilyResolution resolved in OrderedNumericFamily(family, descriptor, cancellationToken)) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeTrueTypeFont candidate = resolved.Font!;
                if (!string.IsNullOrEmpty(text) && !candidate.HasGlyphs(text!)) {
                    if (synthesisCandidate == null && OfficeMissingSpaceMetrics.CoversWithSynthesis(candidate, text!))
                        synthesisCandidate = candidate;
                    continue;
                }
                resolvedStyle = candidate.FaceDescriptor.ToStyle();
                return candidate;
            }
        }
        if (synthesisCandidate != null) resolvedStyle = synthesisCandidate.FaceDescriptor.ToStyle();
        return synthesisCandidate;
    }

    private static List<FontFamilyResolution> OrderedNumericFamily(string family, OfficeFontFaceDescriptor descriptor,
        CancellationToken cancellationToken = default) {
        return OrderFaces(GetNumericFamily(family, cancellationToken), descriptor);
    }

    // The sort is stable, so faces with the same attributes keep the order of LoadFamilyFaces.
    private static List<FontFamilyResolution> OrderFaces(IReadOnlyList<FontFamilyResolution> faces, OfficeFontFaceDescriptor descriptor) =>
        faces.OrderBy(face => face.Font!.FaceDescriptor, Comparer<OfficeFontFaceDescriptor>.Create(
            (left, right) => OfficeFontFaceMatcher.Compare(left, right, descriptor))).ToList();

    /// <summary>The faces of a family among the given files, best match for the requested attributes first.</summary>
    internal static IReadOnlyList<OfficeTrueTypeFont> OrderFamilyFaces(string family, IEnumerable<string> paths,
        OfficeFontFaceDescriptor descriptor) =>
        OrderFaces(LoadFamilyFaces(NormalizeFontFamilyKey(family), paths, CancellationToken.None), descriptor)
            .Select(face => face.Font!).ToList();

    private static IReadOnlyList<FontFamilyResolution> GetNumericFamily(string family, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string key = NormalizeFontFamilyKey(family);
        lock (FontCacheLock) { if (NumericFamilyCache.TryGetValue(key, out var cached)) return cached; }
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // The directory scan does not depend on the style, so list the font folders once rather
        // than once per style; paths are still added in the same order.
        List<string>? directoryPaths = null;
        foreach (OfficeFontStyle style in new[] { OfficeFontStyle.Regular, OfficeFontStyle.Bold, OfficeFontStyle.Italic, OfficeFontStyle.Bold | OfficeFontStyle.Italic }) {
            foreach (string path in CandidateStyledFamilyPaths(key, style, cancellationToken, includeDirectories: false)) {
                cancellationToken.ThrowIfCancellationRequested();
                paths.Add(path);
            }
            directoryPaths ??= new List<string>(CandidateFontDirectoryPaths(key, cancellationToken));
            foreach (string path in directoryPaths) {
                cancellationToken.ThrowIfCancellationRequested();
                paths.Add(path);
            }
        }
        // Abbreviated Windows filenames include faces beyond the four legacy style flags.
        string windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
        if (key == "segoeui" && windows.Length > 0) {
            foreach (string file in new[] { "segoeuil.ttf", "seguili.ttf", "seguisl.ttf", "seguisli.ttf", "seguisb.ttf", "seguisbi.ttf", "seguibl.ttf", "seguibli.ttf" })
                paths.Add(Path.Combine(windows, "Fonts", file));
        } else if ((key is "leelawadeeui" or "nirmalaui") && windows.Length > 0) {
            paths.Add(Path.Combine(windows, "Fonts", key == "nirmalaui" ? "NirmalaS.ttf" : "LeelUIsl.ttf"));
        }
        IReadOnlyList<FontFamilyResolution> result = LoadFamilyFaces(key, paths, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        lock (FontCacheLock) {
            if (NumericFamilyCache.Count >= 32) NumericFamilyCache.Clear();
            NumericFamilyCache[key] = result;
        }
        return result;
    }

    // A relative can carry the family as its typographic name with the weight and width of the regular face:
    // Aptos Display is a face of "Aptos". Faces whose own family name is the requested one come first.
    private static IReadOnlyList<FontFamilyResolution> LoadFamilyFaces(string key, IEnumerable<string> paths, CancellationToken cancellationToken) {
        var own = new List<FontFamilyResolution>();
        var relatives = new List<FontFamilyResolution>();
        foreach (string path in paths) {
            // Directory matching is by file name, so "Arial" also finds Arial Black and the 23 MB
            // Arial Unicode. Their name tables already show they belong to another family.
            if (!MayHaveFamilyKey(path, key)) continue;
            foreach (OfficeTrueTypeFont font in LoadFaces(path)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (font.HasFamilyKey(key, ownNameOnly: true)) own.Add(new FontFamilyResolution(font, path));
                else if (font.HasFamilyKey(key)) relatives.Add(new FontFamilyResolution(font, path));
            }
        }
        own.AddRange(relatives);
        return own.AsReadOnly();
    }

    private static OfficeFontFaceDescriptor ReadFaceDescriptor(byte[] data, Dictionary<string, int> tables, IReadOnlyDictionary<string, int> lengths, OfficeFontStyle style) {
        int weight = (style & OfficeFontStyle.Bold) != 0 ? 700 : 400;
        double stretch = 100D;
        OfficeFontSlant slant = (style & OfficeFontStyle.Italic) != 0 ? OfficeFontSlant.Italic : OfficeFontSlant.Normal;
        if (tables.TryGetValue("OS/2", out int offset) && lengths.TryGetValue("OS/2", out int length) && length >= 8) {
            int declaredWeight = ReadUInt16(data, offset + 4), width = ReadUInt16(data, offset + 6);
            if (declaredWeight >= 1 && declaredWeight <= 1000) weight = declaredWeight;
            if (width >= 1 && width <= 9) stretch = new[] { 50D, 62.5D, 75D, 87.5D, 100D, 112.5D, 125D, 150D, 200D }[width - 1];
            if (length >= 64) {
                int selection = ReadUInt16(data, offset + 62);
                if ((selection & 512) != 0) slant = OfficeFontSlant.Oblique;
                else if ((selection & 1) != 0) slant = OfficeFontSlant.Italic;
            }
        }
        return new OfficeFontFaceDescriptor(weight, stretch, slant);
    }

    // Some system collections, such as Myanmar Sangam MN and Sinhala Sangam MN on macOS, give their bold
    // face the regular weight and flags, so only its subfamily name tells the two faces apart.
    private OfficeFontFaceDescriptor WithNamedBold(OfficeFontFaceDescriptor declared) =>
        declared.Weight == 400 && !_variationModel.IsVariable
            && FirstName(2) is string subfamily
            && (subfamily.Equals("Bold", StringComparison.OrdinalIgnoreCase)
                || subfamily.Equals("Bold Italic", StringComparison.OrdinalIgnoreCase))
            ? new OfficeFontFaceDescriptor(700, declared.StretchPercent, declared.Slant)
            : declared;
}
