using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Gives a frame's fonts names that are unique in the document that contains it. Every document resolves family names
/// on its own, but the encoders look all of them up in one collection.
/// </summary>
internal sealed class HtmlRenderFrameFonts {
    private readonly HtmlRenderFontFaceUsage? _parentUsage;
    private readonly HashSet<string> _frameNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, OfficeFontFace[]> _frameFaces = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _renamed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _requests = new(StringComparer.Ordinal);
    private readonly string _defaultFamily;

    internal HtmlRenderFrameFonts(OfficeFontFaceCollection parentFonts, HtmlRenderFontFaceUsage? parentUsage,
        OfficeFontFaceCollection frameFonts, HtmlRenderFontFaceUsage frameUsage, string defaultFamily) {
        _parentUsage = parentUsage;
        _defaultFamily = defaultFamily;
        foreach (IGrouping<string, OfficeFontFace> family in frameFonts.Faces.GroupBy(face => face.FamilyName, StringComparer.OrdinalIgnoreCase)) {
            OfficeFontFace[] faces = family.ToArray();
            _frameFaces.Add(family.Key, faces);
            _frameNames.Add(family.Key);
            foreach (OfficeFontFace face in faces) _frameNames.Add(face.ResourceFamilyName);
            // Installed and caller-supplied faces are the same everywhere; only a document's own rules redefine a name.
            if (!frameUsage.Declares(family.Key) && parentUsage?.Declares(family.Key) != true) continue;
            OfficeFontFace[] parentFaces = parentFonts.Faces
                .Where(face => string.Equals(face.FamilyName, family.Key, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (OfficeFontFaceCollection.HaveSameFaces(parentFaces, faces)) continue;
            AddGeneratedNames(_renamed, family.Key, faces);
        }
        frameFonts.RenameFamilies(family => _renamed.TryGetValue(family, out string? renamed) ? renamed : family);
        Fonts = frameFonts;
    }

    /// <summary>The frame's faces under the names its renamed content uses.</summary>
    internal OfficeFontFaceCollection Fonts { get; }

    /// <summary>Whether any name can differ, so unaffected frames keep their scene.</summary>
    internal bool ChangesNames => _renamed.Count > 0 || _parentUsage?.DeclaresFamilies == true;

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
                if (_frameFaces.TryGetValue(family.Key, out OfficeFontFace[]? frameFaces)
                    && OfficeFontFaceCollection.HaveSameFaces(frameFaces, faces)) continue;
                AddGeneratedNames(own ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), family.Key, faces);
            }
        }
        return drawing.WithRenamedFonts(
            family => own != null && own.TryGetValue(family, out string? renamed) || _renamed.TryGetValue(family, out renamed) ? renamed! : family,
            own == null ? RenameRequest : families => CreateRequest(families, own), cancellationToken);
    }

    private static void AddGeneratedNames(Dictionary<string, string> names, string family, OfficeFontFace[] faces) {
        string suffix = OfficeFontFaceCollection.CreateContentSuffix(faces);
        names[family] = OfficeFontFaceCollection.CreateGeneratedName(family, suffix);
        foreach (OfficeFontFace face in faces)
            names[face.ResourceFamilyName] = OfficeFontFaceCollection.CreateGeneratedName(face.ResourceFamilyName, suffix);
    }

    /// <summary>
    /// Renames a requested family list. A name that only the containing document declares means nothing in the frame,
    /// so it leaves the list and the next family is used.
    /// </summary>
    internal string RenameRequest(string families) {
        if (!_requests.TryGetValue(families, out string? request)) _requests[families] = request = CreateRequest(families, own: null);
        return request;
    }

    private string CreateRequest(string families, Dictionary<string, string>? own) {
        List<OfficeFontFamilyParser.FamilyReference> names = OfficeFontFamilyParser.ParseCssReferences(families);
        var result = new List<string>(names.Count);
        bool changed = false;
        foreach (OfficeFontFamilyParser.FamilyReference name in names) {
            if (own != null && own.TryGetValue(name.Name, out string? renamed) || _renamed.TryGetValue(name.Name, out renamed)) {
                result.Add(OfficeFontFamilyParser.SerializeLiteral(renamed!));
                changed = true;
            } else if (IsDeclaredOnlyByParent(name.Name)) {
                changed = true;
            } else {
                result.Add(name.IsQuoted ? OfficeFontFamilyParser.Quote(name.Name) : name.Name);
            }
        }
        if (result.Count == 0) result.Add(IsDeclaredOnlyByParent(_defaultFamily) ? "sans-serif" : _defaultFamily);
        return changed ? string.Join(", ", result) : families;
    }

    private bool IsDeclaredOnlyByParent(string family) => _parentUsage?.Declares(family) == true && !_frameNames.Contains(family);
}
