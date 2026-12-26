using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Gives a frame's fonts names that are unique in the document that contains it. Every document resolves family names
/// on its own, but the encoders look all of them up in one collection.
/// </summary>
internal sealed class HtmlRenderFrameFonts {
    private readonly HtmlRenderFontFaceUsage? _parentUsage;
    private readonly Dictionary<string, OfficeFontFace[]> _faces = new(StringComparer.OrdinalIgnoreCase);
    // Every family and resource name of the frame's faces, with the name that its output uses.
    private readonly Dictionary<string, string> _names = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _requests = new(StringComparer.Ordinal);

    internal HtmlRenderFrameFonts(OfficeFontFaceCollection parentFonts, HtmlRenderFontFaceUsage? parentUsage,
        OfficeFontFaceCollection frameFonts, HtmlRenderFontFaceUsage frameUsage) {
        _parentUsage = parentUsage;
        // A formula's default family selects any known mathematical font, so one declared font can affect all of them.
        bool renamed = false, mathDeclared = frameUsage.DeclaresMathFont || parentUsage?.DeclaresMathFont == true;
        foreach (IGrouping<string, OfficeFontFace> family in frameFonts.Faces.GroupBy(face => face.FamilyName, StringComparer.OrdinalIgnoreCase)) {
            OfficeFontFace[] faces = family.ToArray();
            _faces.Add(family.Key, faces);
            AddNames(_names, family.Key, faces, suffix: string.Empty);
            // Installed and caller-supplied faces are the same everywhere; only a document's own rules redefine a name.
            if (!frameUsage.Declares(family.Key) && parentUsage?.Declares(family.Key) != true
                && !(mathDeclared && OfficeSystemFontFamilyAliases.IsMathCandidate(family.Key))) continue;
            OfficeFontFace[] parentFaces = parentFonts.Faces
                .Where(face => string.Equals(face.FamilyName, family.Key, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (OfficeFontFaceCollection.HaveSameFaces(parentFaces, faces)) continue;
            AddNames(_names, family.Key, faces, OfficeFontFaceCollection.CreateContentSuffix(faces));
            renamed = true;
        }
        ChangesNames = renamed || parentUsage?.DeclaresFamilies == true;
        frameFonts.RenameFamilies(family => _names.TryGetValue(family, out string? name) ? name : family);
        Fonts = frameFonts;
    }

    /// <summary>The frame's faces under the names its renamed content uses.</summary>
    internal OfficeFontFaceCollection Fonts { get; }

    /// <summary>Whether any name can differ, so unaffected frames keep their scene.</summary>
    internal bool ChangesNames { get; }

    /// <summary>
    /// Renames the fonts of an SVG image or formula. An SVG image can bring its own faces, which only its text uses,
    /// so families that differ from the frame's get names of their own.
    /// </summary>
    internal HtmlRenderDrawing Rename(HtmlRenderDrawing drawing, CancellationToken cancellationToken) {
        Dictionary<string, string>? own = null;
        if (drawing.InnerDrawing.HasScopedFonts) {
            foreach (IGrouping<string, OfficeFontFace> family in drawing.InnerDrawing.Fonts.Faces
                         .Where(face => !face.HasGeneratedFamilyName).GroupBy(face => face.FamilyName, StringComparer.OrdinalIgnoreCase)) {
                OfficeFontFace[] faces = family.ToArray();
                own ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (_faces.TryGetValue(family.Key, out OfficeFontFace[]? frameFaces) && OfficeFontFaceCollection.HaveSameFaces(frameFaces, faces)) {
                    foreach (string name in faces.Select(face => face.ResourceFamilyName).Append(family.Key)) own[name] = _names[name];
                } else {
                    AddNames(own, family.Key, faces, OfficeFontFaceCollection.CreateContentSuffix(faces));
                }
            }
        }
        return drawing.WithRenamedFonts(
            family => own != null && own.TryGetValue(family, out string? name) || _names.TryGetValue(family, out name) ? name! : family,
            own == null ? RenameRequest : families => CreateRequest(families, own), cancellationToken);
    }

    private static void AddNames(Dictionary<string, string> names, string family, OfficeFontFace[] faces, string suffix) {
        names[family] = OfficeFontFaceCollection.CreateGeneratedName(family, suffix);
        foreach (OfficeFontFace face in faces)
            names[face.ResourceFamilyName] = OfficeFontFaceCollection.CreateGeneratedName(face.ResourceFamilyName, suffix);
    }

    /// <summary>
    /// Finds the output names of the faces that a requested family selects, best first. An SVG image uses its own faces
    /// before the frame's, and the generic <c>math</c> family selects any known mathematical font.
    /// </summary>
    private IReadOnlyList<string> FindNames(string family, Dictionary<string, string>? own) {
        foreach (Dictionary<string, string>? names in new[] { own, _names }) {
            if (names == null) continue;
            if (names.TryGetValue(family, out string? name)) return new[] { name };
            if (!OfficeSystemFontFamilyAliases.IsMath(family)) continue;
            string[] math = names.Keys.Where(OfficeSystemFontFamilyAliases.IsMathCandidate)
                .OrderBy(OfficeSystemFontFamilyAliases.MathFamilyRank).Select(key => names[key]).ToArray();
            if (math.Length > 0) return math;
        }
        return Array.Empty<string>();
    }

    /// <summary>
    /// Renames a requested family list. A name that only the containing document can supply means nothing in the frame,
    /// so it becomes one that no document declares and finds the same installed or standard font as in the frame's own layout.
    /// </summary>
    internal string RenameRequest(string families) {
        if (!_requests.TryGetValue(families, out string? request)) _requests[families] = request = CreateRequest(families, own: null);
        return request;
    }

    private string CreateRequest(string families, Dictionary<string, string>? own) {
        var result = new List<string>();
        bool changed = false;
        foreach (OfficeFontFamilyParser.FamilyReference family in OfficeFontFamilyParser.ParseCssReferences(families)) {
            IReadOnlyList<string> names = FindNames(family.Name, own);
            if (names.Count == 0 && ParentCanSupply(family.Name)) names = new[] { OfficeFontFaceCollection.CreateUndeclaredName(family.Name) };
            if (names.Count == 0 || names.Count == 1 && string.Equals(names[0], family.Name, StringComparison.OrdinalIgnoreCase)) {
                result.Add(family.IsQuoted ? OfficeFontFamilyParser.Quote(family.Name) : family.Name);
            } else {
                result.AddRange(names.Select(OfficeFontFamilyParser.SerializeLiteral));
                changed = true;
            }
        }
        return changed ? string.Join(", ", result) : families;
    }

    // Output can also replace a family with a similar one, and a formula's default family with any mathematical font.
    private bool ParentCanSupply(string family) => _parentUsage is { DeclaresFamilies: true } parent
        && (parent.Declares(family)
            || OfficeSystemFontFamilyAliases.IsMath(family) && parent.DeclaresMathFont
            || OfficeDocumentFontSubstitutions.Enumerate(family).Any(parent.Declares));
}
