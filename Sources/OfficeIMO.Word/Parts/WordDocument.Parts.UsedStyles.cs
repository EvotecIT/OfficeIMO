using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Adds a requested library style and its dependencies without replacing authored definitions.</summary>
    internal void EnsureStyleDefinition(string styleId) {
        if (_ownedModel == null || FileOpenAccess == FileAccess.Read || string.IsNullOrEmpty(styleId)) return;
        WordInlineStyles.Ensure(this, styleId);
    }

    /// <summary>Installs styles referenced by a newly generated content block, without scanning the loaded document.</summary>
    internal void EnsureContentStyleDefinitions(OfficeXmlNode content) {
        if (_ownedModel == null || FileOpenAccess == FileAccess.Read) return;
        foreach (OfficeXmlNode reference in content.DescendantElements(excludeUnknownContent: true)) {
            if (reference.NamespaceId != WordXml.W || reference.LocalName is not ("pStyle" or "rStyle" or "tblStyle")) continue;
            string? styleId = reference.WVal();
            if (string.IsNullOrEmpty(styleId)) continue;
            WordInlineStyles.Ensure(this, styleId!);
        }
    }
}
