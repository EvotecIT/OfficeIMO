using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Builds Word's default package from its markup and style definitions.</summary>
internal static class WordDefaultPackage {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const string Main = "/word/document.xml";
    private const string Styles = "/word/styles.xml";
    private const string Theme = "/word/theme/theme1.xml";
    private const string WordType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Relationships = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private static readonly Lazy<byte[]> NativeStyles = new(CreateStyles);
    private static readonly Lazy<OfficeXmlTree> StyleTemplates = new(() => {
        byte[] markup = NativeStyles.Value;
        return OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
    });

    internal static byte[] DefaultStylesMarkup => NativeStyles.Value;

    internal static OfficeXmlNode FindLibraryStyle(string id) {
        OfficeXmlTree tree = StyleTemplates.Value;
        var root = new OfficeXmlNode(tree, tree.Root);
        foreach (OfficeXmlNode style in root.Children(W, "style")) {
            if (style.WAttr("styleId") == id) return style;
        }
        return default;
    }

    /// <summary>Reads a part of a cached seed without opening the package for editing.</summary>
    internal static byte[] ReadPart(byte[] packageBytes, string name) {
        using var source = new MemoryStream(packageBytes, writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source);
        return package.ReadPartBytes(name);
    }

    internal static byte[] Create(string mainType, bool themed) {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Create();
        SetXmlDefault(package.ContentTypes, mainType);
        AddEmbeddedPart(package, Main, "document.xml", contentType: null);
        package.AddRelationship(null, OfficeOpcPackage.OfficeDocumentRelationshipType, "word/document.xml");
        package.CreateBinaryPart(Styles, WordType + "styles+xml", NativeStyles.Value);
        package.AddRelationship(Main, Relationships + "styles", "styles.xml", id: "rId1");
        AddDocumentPart(package, "webSettings", id: "rId3");
        AddDocumentPart(package, "settings", id: "rId2");
        AddDocumentPart(package, "endnotes", id: "rId4");
        AddDocumentPart(package, "footnotes", id: "rId5");
        AddDocumentPart(package, "fontTable", id: "rId6");
        AddEmbeddedPart(package, Theme, "theme.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
        package.AddRelationship(Main, Relationships + "theme", "theme/theme1.xml", id: "rId7");

        if (themed) {
            OfficeXmlTree styles = package.GetXml(Styles);
            OfficeXmlTree theme = package.GetXml(Theme);
            WordDocument.ApplyCreationDefaults(new OfficeXmlNode(styles, styles.Root),
                new OfficeXmlNode(theme, theme.Root), OfficeTheme.Default, useRoleFormatting: false);
        }
        OrderContentTypeOverrides(package.ContentTypes);
        using var output = new MemoryStream();
        package.Save(output);
        return output.ToArray();
    }

    private static void AddDocumentPart(OfficeOpcEditablePackage package, string name, string id) {
        string file = name + ".xml";
        AddEmbeddedPart(package, "/word/" + file, file, WordType + name + "+xml");
        package.AddRelationship(Main, Relationships + name, file, id: id);
    }

    private static void AddEmbeddedPart(OfficeOpcEditablePackage package, string name, string resource, string? contentType) {
        using Stream markup = WordEmbeddedMarkup.OpenDefaultPart(resource);
        using var content = new MemoryStream();
        markup.CopyTo(content);
        package.CreateBinaryPart(name, contentType, content.ToArray());
    }

    private static void SetXmlDefault(OfficeXmlTree tree, string contentType) {
        int ns = OfficeXmlNamespaces.ContentTypes;
        for (int entry = tree.FindChild(tree.Root, ns, "Default"); entry != OfficeXmlTree.NoNode;
             entry = tree.FindNextSibling(entry, ns, "Default")) {
            if (tree.GetAttribute(entry, OfficeXmlNamespaces.None, "Extension") != "xml") continue;
            tree.SetAttribute(entry, OfficeXmlNamespaces.None, "ContentType", contentType);
            tree.Remove(entry);
            tree.InsertBefore(tree.Root, entry, tree.FirstChildOf(tree.Root));
            return;
        }
    }

    private static void OrderContentTypeOverrides(OfficeXmlTree tree) {
        var types = new OfficeXmlNode(tree, tree.Root);
        var overrides = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode part in types.Children(OfficeXmlNamespaces.ContentTypes, "Override")) overrides.Add(part);
        overrides.Sort((left, right) => string.CompareOrdinal(left.Attribute("PartName"), right.Attribute("PartName")));
        foreach (OfficeXmlNode part in overrides) {
            part.Remove();
            types.Append(part);
        }
    }

    private static byte[] CreateStyles() {
        OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), W, "styles", 1024);
        var styles = new OfficeXmlNode(tree, tree.Root);
        styles.DeclareNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        styles.DeclareNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        styles.DeclareNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
        styles.DeclareNamespace("w14", WordXml.W14);
        styles.DeclareNamespace("w15", WordXml.W15);
        styles.DeclareNamespace("w16cex", "http://schemas.microsoft.com/office/word/2018/wordml/cex");
        styles.DeclareNamespace("w16cid", "http://schemas.microsoft.com/office/word/2016/wordml/cid");
        styles.DeclareNamespace("w16", "http://schemas.microsoft.com/office/word/2018/wordml");
        styles.DeclareNamespace("w16sdtdh", "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash");
        styles.DeclareNamespace("w16se", "http://schemas.microsoft.com/office/word/2015/wordml/symex");
        styles.SetAttribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable", "w14 w15 w16se w16cid w16 w16cex w16sdtdh");

        AddStyleMarkup(styles, WordEmbeddedMarkup.GetDefaultStyleMarkup("docDefaults"));
        AddStyleMarkup(styles, WordEmbeddedMarkup.GetDefaultStyleMarkup("latentStyles"));
        AddStyleMarkup(styles, Encoding.UTF8.GetBytes(WordTableStyles.GetStyleMarkup(WordTableStyle.TableNormal)!));
        foreach (WordParagraphStyles style in global::OfficeIMO.Internal.EnumCompat.GetValues<WordParagraphStyles>()) {
            if (style == WordParagraphStyles.Custom) continue;
            string id = style.ToStringStyle();
            OfficeXmlNode visual = style switch {
                WordParagraphStyles.Title => WordThemeDefaults.CreateTitle(styles, OfficeTheme.Default),
                WordParagraphStyles.Subtitle => WordThemeDefaults.CreateSubtitle(styles, OfficeTheme.Default),
                _ when WordThemeDefaults.TryHeadingLevel(id, out int level) && level <= 6 => WordThemeDefaults.CreateHeading(styles, level, OfficeTheme.Default),
                _ => default
            };
            if (visual.Exists) styles.Append(visual);
            else AddStyleMarkup(styles, WordEmbeddedMarkup.GetDefaultStyleMarkup(id));
        }

        foreach (WordCharacterStyles style in global::OfficeIMO.Internal.EnumCompat.GetValues<WordCharacterStyles>()) {
            string id = style.ToStringStyle();
            if (id.EndsWith("Char", StringComparison.Ordinal) &&
                WordThemeDefaults.TryHeadingLevel(id.Substring(0, id.Length - 4), out int level) && level <= 6) {
                styles.Append(WordThemeDefaults.CreateHeadingCharacter(styles, level, OfficeTheme.Default));
            } else {
                AddStyleMarkup(styles, WordEmbeddedMarkup.GetDefaultStyleMarkup(id));
            }
        }
        foreach (string id in AdditionalStyles) AddStyleMarkup(styles, WordEmbeddedMarkup.GetDefaultStyleMarkup(id));
        WordTableOfContentStyles.EnsureDefined(styles, default);
        return tree.WriteElement(tree.Root);
    }

    private static readonly string[] AdditionalStyles = {
        "NoList", "Header", "HeaderChar", "Footer", "FooterChar", "FootnoteText", "FootnoteTextChar",
        "FootnoteReference", "EndnoteText", "EndnoteTextChar", "EndnoteReference"
    };

    private static void AddStyleMarkup(OfficeXmlNode owner, byte[] markup) {
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, owner.Tree!.Namespaces);
        OfficeXmlNode style = owner.Append(new OfficeXmlNode(tree, tree.Root));
        const int xmlns = OfficeXmlNamespaces.Xmlns;
        string? inheritedWordNamespace = owner.Attribute(xmlns, "w");
        if (inheritedWordNamespace != null && style.Attribute(xmlns, "w") == inheritedWordNamespace) {
            style.RemoveAttribute(xmlns, "w");
        }
    }
}
