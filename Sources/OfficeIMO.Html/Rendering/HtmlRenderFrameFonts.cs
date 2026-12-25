using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Gives a frame's fonts names that are unique in the document that contains it. Every document resolves family names
/// on its own, but the encoders look all of them up in one collection.
/// </summary>
internal sealed class HtmlRenderFrameFonts {
    private readonly HtmlRenderFontFaceUsage? _parentUsage;
    private readonly HashSet<string> _frameNames = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _renamed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _requests = new(StringComparer.Ordinal);
    private readonly string _defaultFamily;

    internal HtmlRenderFrameFonts(OfficeFontFaceCollection parentFonts, HtmlRenderFontFaceUsage? parentUsage,
        OfficeFontFaceCollection frameFonts, HtmlRenderFontFaceUsage frameUsage, string defaultFamily) {
        _parentUsage = parentUsage;
        _defaultFamily = defaultFamily;
        foreach (IGrouping<string, OfficeFontFace> family in frameFonts.Faces.GroupBy(face => face.FamilyName, StringComparer.OrdinalIgnoreCase)) {
            OfficeFontFace[] faces = family.ToArray();
            _frameNames.Add(family.Key);
            foreach (OfficeFontFace face in faces) _frameNames.Add(face.ResourceFamilyName);
            // Installed and caller-supplied faces are the same everywhere; only a document's own rules redefine a name.
            if (!frameUsage.Declares(family.Key) && parentUsage?.Declares(family.Key) != true) continue;
            OfficeFontFace[] parentFaces = parentFonts.Faces
                .Where(face => string.Equals(face.FamilyName, family.Key, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (OfficeFontFaceCollection.HaveSameFaces(parentFaces, faces)) continue;
            string suffix = OfficeFontFaceCollection.CreateContentSuffix(faces);
            _renamed[family.Key] = family.Key + suffix;
            foreach (OfficeFontFace face in faces) _renamed[face.ResourceFamilyName] = face.ResourceFamilyName + suffix;
        }
        frameFonts.RenameFamilies(RenameFace);
        Fonts = frameFonts;
    }

    /// <summary>The frame's faces under the names its renamed content uses.</summary>
    internal OfficeFontFaceCollection Fonts { get; }

    /// <summary>Whether any name can differ, so unaffected frames keep their scene.</summary>
    internal bool ChangesNames => _renamed.Count > 0 || _parentUsage?.DeclaresFamilies == true;

    internal string RenameFace(string family) => _renamed.TryGetValue(family, out string? renamed) ? renamed : family;

    /// <summary>
    /// Renames a requested family list. A name that only the containing document declares means nothing in the frame,
    /// so it leaves the list and the next family is used.
    /// </summary>
    internal string RenameRequest(string families) {
        if (_requests.TryGetValue(families, out string? known)) return known;
        List<OfficeFontFamilyParser.FamilyReference> names = OfficeFontFamilyParser.ParseCssReferences(families);
        var result = new List<string>(names.Count);
        bool changed = false;
        foreach (OfficeFontFamilyParser.FamilyReference name in names) {
            if (_renamed.TryGetValue(name.Name, out string? renamed)) {
                result.Add(OfficeFontFamilyParser.SerializeLiteral(renamed));
                changed = true;
            } else if (IsDeclaredOnlyByParent(name.Name)) {
                changed = true;
            } else {
                result.Add(name.IsQuoted ? OfficeFontFamilyParser.Quote(name.Name) : name.Name);
            }
        }
        if (result.Count == 0) result.Add(IsDeclaredOnlyByParent(_defaultFamily) ? "sans-serif" : _defaultFamily);
        string request = changed ? string.Join(", ", result) : families;
        _requests[families] = request;
        return request;
    }

    private bool IsDeclaredOnlyByParent(string family) => _parentUsage?.Declares(family) == true && !_frameNames.Contains(family);
}
