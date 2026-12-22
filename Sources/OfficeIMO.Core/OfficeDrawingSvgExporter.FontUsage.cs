using System.Xml.Linq;

namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingSvgExporter {
    // Each embedded face is a whole font program, so only the faces that exported text can select are kept.
    // A viewer picks a face by CSS matching on the text's family, weight, style and stretch; OfficeIMO's
    // own reading also takes another face of the family for glyphs the matched face lacks. Both are kept.
    internal sealed class SvgFontUsage {
        private readonly OfficeFontFaceCollection _fonts;
        private readonly HashSet<OfficeFontFace> _faces = new HashSet<OfficeFontFace>();
        private readonly HashSet<(string Family, OfficeFontFaceDescriptor? Request)> _matched = new HashSet<(string, OfficeFontFaceDescriptor?)>();
        private bool _all;

        // A face whose licence forbids embedding has no rule, so no reader of the SVG ever sees it.
        internal SvgFontUsage(OfficeFontFaceCollection fonts) => _fonts = fonts.WithOutlineEmbeddingAllowed();

        internal bool Contains(OfficeFontFace face) => _all || _faces.Contains(face);

        // A text element sets the first available font for its decorations even when its tspans carry
        // the text, so every text and tspan element is a request for all of the text it contains.
        internal void Observe(XElement element) {
            if (_all || _fonts.Faces.Count == 0) return;
            string text = element.Value;
            if (text.Length == 0) return;
            string? families = null;
            OfficeFontFaceDescriptor? request = OfficeFontFaceDescriptor.Regular;
            foreach (XElement scope in element.AncestorsAndSelf().Reverse()) {
                // Relative values such as lighter count from the parent, not from this element's other declaration.
                OfficeFontFaceDescriptor? parent = request;
                foreach (XAttribute attribute in scope.Attributes()) {
                    if (attribute.Name.Namespace == XNamespace.None) Apply(attribute.Name.LocalName, attribute.Value, parent, ref families, ref request);
                }
                // Declarations in a style attribute override presentation attributes.
                string? style = scope.Attribute("style")?.Value;
                if (style == null) continue;
                foreach (string declaration in style.Split(';')) {
                    int colon = declaration.IndexOf(':');
                    if (colon > 0) Apply(declaration.Substring(0, colon).Trim().ToLowerInvariant(), declaration.Substring(colon + 1), parent, ref families, ref request);
                }
            }
            if (_all || families == null) return;
            List<string> names = OfficeFontFamilyParser.Parse(families);
            foreach (string family in names) {
                if (_matched.Add((family, request))) Match(family, request);
            }
            if (request is not { } requested) return;
            foreach (OfficeFontFallbackRun run in _fonts.PlanFallbackRuns(text, families, requested)) {
                if (!_fonts.TryResolveFaceForText(run.Text, run.FamilyRequest, out OfficeFontFace? face, requested)
                    || face is not { } resolved) continue;
                // A face reached only through the collection's fallback families has no family in the markup.
                if (names.Exists(family => Declares(resolved, family))) _faces.Add(resolved);
            }
        }

        // A value this cannot read leaves the request unknown, which keeps every face of its families.
        private void Apply(string name, string value, OfficeFontFaceDescriptor? parent, ref string? families, ref OfficeFontFaceDescriptor? request) {
            switch (name) {
                case "font-family":
                    if (!value.Trim().Equals("inherit", StringComparison.OrdinalIgnoreCase)) families = value;
                    break;
                case "font-weight":
                    if (request is { } weighted && parent is { } inheritedWeight) request = OfficeFontFaceCssParser.TryWeight(value, inheritedWeight.Weight, out int weight)
                        ? new OfficeFontFaceDescriptor(weight, weighted.StretchPercent, weighted.Slant, weighted.ObliqueAngleDegrees) : null;
                    break;
                case "font-style":
                    if (request is { } slanted) request = OfficeFontFaceCssParser.TrySlant(value, slanted, out OfficeFontSlant slant, out double angle)
                        ? new OfficeFontFaceDescriptor(slanted.Weight, slanted.StretchPercent, slant, angle) : null;
                    break;
                case "font-stretch":
                    if (request is { } stretched && parent is { } inheritedStretch) request = OfficeFontFaceCssParser.TryStretch(value, inheritedStretch.StretchPercent, out double stretch)
                        ? new OfficeFontFaceDescriptor(stretched.Weight, stretch, stretched.Slant, stretched.ObliqueAngleDegrees) : null;
                    break;
                case "font":
                    // The shorthand can also name the family, so no face can be ruled out.
                    _all = true;
                    break;
            }
        }

        private void Match(string family, OfficeFontFaceDescriptor? request) {
            var faces = new List<OfficeFontFace>();
            foreach (OfficeFontFace face in _fonts.Faces) {
                if (Declares(face, family)) faces.Add(face);
            }
            if (faces.Count == 0) return;
            if (request is not { } requested) {
                _faces.UnionWith(faces);
                return;
            }
            // CSS narrows the family by stretch, then style, then weight.
            OfficeFontFace best = faces[0];
            foreach (OfficeFontFace face in faces) {
                if (Compare(face, best, requested) < 0) best = face;
            }
            faces.RemoveAll(face => face.Descriptor.StretchPercent != best.Descriptor.StretchPercent);
            // Browsers order oblique angles against italic and normal differently, so the style is
            // narrowed only among normal and italic faces, which every browser tells apart.
            if (!faces.Exists(face => face.Descriptor.Slant == OfficeFontSlant.Oblique)
                && faces.Exists(face => face.Descriptor.Slant == requested.Slant)) {
                faces.RemoveAll(face => face.Descriptor.Slant != requested.Slant);
            }
            // Within one style the nearest weight wins; faces that differ only by unicode-range share it.
            foreach (OfficeFontFace face in faces) {
                if (!faces.Exists(other => SameStyle(other, face) && Compare(other, face, requested) < 0)) _faces.Add(face);
            }
        }

        private static int Compare(OfficeFontFace left, OfficeFontFace right, OfficeFontFaceDescriptor requested) =>
            OfficeFontFaceCollection.CompareFaceDescriptors(left.Descriptor, right.Descriptor, requested);

        private static bool SameStyle(OfficeFontFace left, OfficeFontFace right) =>
            left.Descriptor.Slant == right.Descriptor.Slant
            && left.Descriptor.ObliqueAngleDegrees.Equals(right.Descriptor.ObliqueAngleDegrees);

        // AppendEmbeddedFonts declares every face under its resource family and its family name.
        private static bool Declares(OfficeFontFace face, string family) =>
            string.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase)
            || string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase);
    }
}
