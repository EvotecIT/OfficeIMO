using System.Xml.Linq;

namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingSvgExporter {
    // Only the faces that exported text can select are embedded, each reduced to the characters it can draw.
    // A viewer picks a face by CSS matching on the text's family, weight, style and stretch; OfficeIMO's
    // own reading also takes another face of the family for glyphs the matched face lacks. Both are kept.
    internal sealed class SvgFontUsage {
        private readonly OfficeFontFaceCollection _fonts;
        // The text of each face, apart for text that names its resource family and text that names its own family.
        private readonly Dictionary<(OfficeFontFace Face, bool Resource), OfficeFontSubsetText> _texts = new Dictionary<(OfficeFontFace, bool), OfficeFontSubsetText>();
        private readonly Dictionary<(string Family, OfficeFontFaceDescriptor? Request), List<OfficeFontFace>> _matched = new Dictionary<(string, OfficeFontFaceDescriptor?), List<OfficeFontFace>>();
        private bool _all;

        // A face whose licence forbids embedding has no rule, so no reader of the SVG ever sees it.
        internal SvgFontUsage(OfficeFontFaceCollection fonts) => _fonts = fonts.WithOutlineEmbeddingAllowed();

        internal bool Contains(OfficeFontFace face) => _all || _texts.ContainsKey((face, true)) || _texts.ContainsKey((face, false));

        /// <summary>Whether text names <paramref name="family"/> for a face, and that text, or null when it is not known.</summary>
        internal bool TryGetText(OfficeFontFace face, string family, out OfficeFontSubsetText? text) {
            text = null;
            return _all || _texts.TryGetValue((face, IsResourceFamily(face, family)), out text);
        }

        // A text element sets the first available font for its decorations even when its tspans carry
        // the text, so every text and tspan element selects faces, but only for the text of its own.
        internal void Observe(XElement element) {
            if (_all || _fonts.Faces.Count == 0 || element.Value.Length == 0) return;
            string text = string.Concat(element.DescendantNodes().OfType<XText>()
                .Where(node => node.Ancestors().First(ancestor => ancestor.Name.LocalName is "text" or "tspan") == element)
                .Select(static node => node.Value));
            bool optionalFeatures = false, capitals = false;
            string? families = null;
            OfficeFontFaceDescriptor? request = OfficeFontFaceDescriptor.Regular;
            foreach (XElement scope in element.AncestorsAndSelf().Reverse()) {
                // Relative values such as lighter count from the parent, not from this element's other declaration.
                OfficeFontFaceDescriptor? parent = request;
                foreach (XAttribute attribute in scope.Attributes()) {
                    if (attribute.Name.Namespace != XNamespace.None) continue;
                    optionalFeatures |= ChangesFeatures(attribute.Name.LocalName);
                    capitals |= IsVariant(attribute.Name.LocalName);
                    Apply(attribute.Name.LocalName, attribute.Value, parent, ref families, ref request);
                }
                // Declarations in a style attribute override presentation attributes.
                string? style = scope.Attribute("style")?.Value;
                if (style == null) continue;
                foreach (string declaration in style.Split(';')) {
                    int colon = declaration.IndexOf(':');
                    if (colon <= 0) continue;
                    string name = declaration.Substring(0, colon).Trim().ToLowerInvariant();
                    optionalFeatures |= ChangesFeatures(name);
                    capitals |= IsVariant(name);
                    Apply(name, declaration.Substring(colon + 1), parent, ref families, ref request);
                }
            }
            if (_all || families == null) return;
            // A viewer draws small capitals from the capital letters when the font has none of its own.
            if (capitals) text += OfficeFontSubsetText.GetCapitals(text);
            List<string> names = OfficeFontFamilyParser.Parse(families);
            foreach (string family in names) {
                if (!_matched.TryGetValue((family, request), out List<OfficeFontFace>? faces)) {
                    _matched.Add((family, request), faces = Match(family, request));
                }
                foreach (OfficeFontFace face in faces) AddText(face, family);
                // Later families only serve characters that this one does not have.
                if (faces.Count > 0 && faces.TrueForAll(face => face.Covers(text))) break;
            }
            if (request is not { } requested || text.Length == 0) return;
            foreach (OfficeFontFallbackRun run in _fonts.PlanFallbackRuns(text, families, requested)) {
                if (!_fonts.TryResolveFaceForText(run.Text, run.FamilyRequest, out OfficeFontFace? face, requested)
                    || face is not { } resolved) continue;
                // A face reached only through the collection's fallback families has no family in the markup.
                if (names.Find(family => Declares(resolved, family)) is { } declared) AddText(resolved, declared);
            }

            void AddText(OfficeFontFace face, string family) {
                var key = (face, IsResourceFamily(face, family));
                if (!_texts.TryGetValue(key, out OfficeFontSubsetText? characters)) _texts.Add(key, characters = new OfficeFontSubsetText());
                characters.Add(text);
                // Turkish and Azerbaijani text has a dotted capital.
                if (capitals && text.IndexOf('i') >= 0) characters.Add("\u0130");
                characters.UsesOptionalFeatures |= optionalFeatures;
            }
        }

        private static bool ChangesFeatures(string property) =>
            property == "font-feature-settings" || IsVariant(property);

        private static bool IsVariant(string property) => property.StartsWith("font-variant", StringComparison.Ordinal);

        private static bool IsResourceFamily(OfficeFontFace face, string family) =>
            string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase);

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

        private List<OfficeFontFace> Match(string family, OfficeFontFaceDescriptor? request) {
            var faces = new List<OfficeFontFace>();
            foreach (OfficeFontFace face in _fonts.Faces) {
                if (Declares(face, family)) faces.Add(face);
            }
            if (faces.Count == 0 || request is not { } requested) return faces;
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
            return faces.FindAll(face => !faces.Exists(other => SameStyle(other, face) && Compare(other, face, requested) < 0));
        }

        private static int Compare(OfficeFontFace left, OfficeFontFace right, OfficeFontFaceDescriptor requested) =>
            OfficeFontFaceCollection.CompareFaceDescriptors(left.Descriptor, right.Descriptor, requested);

        private static bool SameStyle(OfficeFontFace left, OfficeFontFace right) =>
            left.Descriptor.Slant == right.Descriptor.Slant
            && left.Descriptor.ObliqueAngleDegrees.Equals(right.Descriptor.ObliqueAngleDegrees);

        // AppendEmbeddedFonts declares a face under its resource family and its family name, where text names them.
        private static bool Declares(OfficeFontFace face, string family) =>
            string.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase)
            || string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase);
    }
}
