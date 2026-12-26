using OfficeIMO.Core.Internal;

namespace OfficeIMO.OpenDocument;

public abstract partial class OdfDocument {
    /// <summary>
    /// Replaces characters XML cannot hold in the content, styles and metadata, for converters whose source format can
    /// store them. Returns the number of texts and attributes changed.
    /// </summary>
    internal int ReplaceInvalidXmlCharacters() {
        int changed = 0;
        foreach (string part in new[] { "content.xml", "styles.xml", "meta.xml" }) {
            if (!Package.ContainsEntry(part)) continue;
            int before = changed;
            foreach (XNode node in GetXml(part).DescendantNodes()) {
                if (node is XText text) {
                    if (OfficeXmlCharacters.IsValid(text.Value)) continue;
                    text.Value = OfficeXmlCharacters.Replace(text.Value);
                    changed++;
                } else if (node is XElement element) {
                    foreach (XAttribute attribute in element.Attributes()) {
                        if (OfficeXmlCharacters.IsValid(attribute.Value)) continue;
                        attribute.Value = OfficeXmlCharacters.Replace(attribute.Value);
                        changed++;
                    }
                }
            }
            if (changed != before) MarkPartDirty(part);
        }
        return changed;
    }
}
