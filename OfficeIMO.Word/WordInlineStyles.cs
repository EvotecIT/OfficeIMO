using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Installs styles from the Word style library when inline content needs them.</summary>
internal static class WordInlineStyles {
    internal static string Use(WordDocument document, string styleId) {
        if (document._ownedModel is not { } model) return document.UseStyleId(styleId);
        if (WordBuiltInStyleNames.IsBuiltInId(styleId)) {
            OfficeXmlNode root = WordPackageView.For(document).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;
            if (!root.WElements("style").Any(style => style.WAttr("styleId") == styleId))
                styleId = model.Styles.FindBuiltInStyleId(styleId) ?? styleId;
        }
        Ensure(document, styleId);
        return styleId;
    }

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
            if (ReadLibraryStyle(document, styleId).IsNone) return;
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
                definition = ReadLibraryStyle(document, id);
                if (definition.IsNone) continue;
                definition = WordParagraph.InsertBeforeTerminalExtension(root, definition);
                definition.RemoveAttribute(WordXml.W, "default");
            }
            foreach (string dependency in new[] { "next", "link", "basedOn" }) {
                if (definition.WChild(dependency).WVal() is { Length: > 0 } name) pending.Push(name);
            }
        }
        model.InvalidateOwnedStyles();
        model.MarkChanged();
    }

    private static OfficeXmlNode ReadLibraryStyle(WordDocument document, string id) {
        if (WordTableStyles.TryGetStyle(id, out WordTableStyle style)) {
            if (style == WordTableStyle.OfficeIMOModern) {
                OfficeXmlNode styles = OfficeXmlNode.None.CreateElement(WordXml.W, "styles");
                return WordThemeDefaults.CreateTableStyle(styles, document.EffectiveCreationTheme);
            }
            if (WordTableStyles.GetStyleMarkup(style) is { } tableMarkup) {
                return ParseLibraryStyle(System.Text.Encoding.UTF8.GetBytes(tableMarkup));
            }
        }
        OfficeXmlNode definition = WordDefaultPackage.FindLibraryStyle(id);
        if (definition.Exists) return definition;
        byte[] markup;
        try {
            markup = WordEmbeddedMarkup.GetDefaultStyleMarkup(id);
        } catch (ArgumentOutOfRangeException) {
            return default;
        }
        OfficeXmlNode parsed = ParseLibraryStyle(markup);
        return parsed.Is(WordXml.W, "style") && parsed.WAttr("styleId") == id ? parsed : default;
    }

    private static OfficeXmlNode ParseLibraryStyle(byte[] markup) {
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        return new OfficeXmlNode(tree, tree.Root);
    }
}
