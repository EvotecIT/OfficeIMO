using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Installs styles from the Word style library when inline content needs them.</summary>
internal static class WordInlineStyles {
    internal static void Ensure(WordDocument document, string styleId) {
        if (document.FileOpenAccess == FileAccess.Read) return;
        if (document._ownedModel is not { } model) {
            document.EnsureStyleDefinition(styleId);
            return;
        }
        if (model.Styles.DefinesWithDependencies(styleId)) return;

        string? path = WordOwnedSave.RelatedParts(model, WordPackageView.StylesRelationshipType).FirstOrDefault();
        OfficeXmlTree styles;
        if (path != null) {
            styles = model.Package.GetXml(path);
        } else {
            const string contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
            path = "/word/styles.xml";
            for (int suffix = 2; model.Package.PartExists(path); suffix++) {
                path = "/word/styles" + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            }
            styles = model.Package.CreateXmlPart(path, contentType, WordXml.W, "styles");
            model.Package.AddRelationship(model.MainPartName, WordPackageView.StylesRelationshipType, path,
                id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        }

        var root = new OfficeXmlNode(styles, styles.Root);
        var pending = new Stack<string>();
        pending.Push(styleId);
        var installed = new HashSet<string>(StringComparer.Ordinal);
        while (pending.Count > 0) {
            string id = pending.Pop();
            if (!installed.Add(id)) continue;
            OfficeXmlNode definition = root.WElements("style").FirstOrDefault(style => style.WAttr("styleId") == id);
            if (definition.IsNone) {
                byte[] markup;
                try {
                    markup = WordEmbeddedMarkup.GetDefaultStyleMarkup(id);
                } catch (ArgumentOutOfRangeException) {
                    continue;
                }
                OfficeXmlTree library = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
                definition = new OfficeXmlNode(library, library.Root);
                definition.RemoveAttribute(WordXml.W, "default");
                definition = WordParagraph.InsertBeforeTerminalExtension(root, definition);
            }
            foreach (string dependency in new[] { "next", "link", "basedOn" }) {
                if (definition.WChild(dependency).WVal() is { Length: > 0 } name) pending.Push(name);
            }
        }
        model.InvalidateOwnedStyles();
        model.MarkChanged();
    }
}
