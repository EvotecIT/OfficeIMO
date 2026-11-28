using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

// Contains private methods for list handling.
public partial class WordList : WordElement {
    private const int WList = OfficeXmlNamespaces.WordprocessingML;
    private OfficeXmlNode _abstractNumLookup;

    private OfficeXmlNode GetAbstractNum() {
        OfficeXmlNode numbering = _document.GetNumberingNode(create: false);
        if (numbering.IsNone) return default;

        if (_abstractId == 0) {
            foreach (OfficeXmlNode instance in numbering.Children(WList, "num")) {
                if (instance.WInt32("numId") != _numberId) continue;
                _abstractId = instance.Child(WList, "abstractNumId").WInt32("val") ?? 0;
                break;
            }
        }

        if (_abstractNumLookup.Parent == numbering && _abstractNumLookup.WInt32("abstractNumId") == _abstractId)
            return _abstractNumLookup;

        _abstractNumLookup = default;
        foreach (OfficeXmlNode definition in numbering.Children(WList, "abstractNum")) {
            if (definition.WInt32("abstractNumId") != _abstractId) continue;
            _abstractNumLookup = definition;
            break;
        }
        return _abstractNumLookup;
    }

    private OfficeXmlNode FirstNumberingRunProperties => GetAbstractNum().Child(WList, "lvl").Child(WList, "rPr");

    private void EditNumberingRunProperties(Action<OfficeXmlNode> edit, bool create) {
        OfficeXmlNode definition = GetAbstractNum();
        foreach (OfficeXmlNode level in definition.Children(WList, "lvl")) {
            OfficeXmlNode properties = level.Child(WList, "rPr");
            if (properties.IsNone && create) properties = AppendNumberingElement(level, "rPr");
            if (!properties.IsNone) edit(properties);
        }
        if (definition.Tree != null) _document._ownedModel?.MarkChanged();
    }

    private static OfficeXmlNode AppendNumberingElement(OfficeXmlNode parent, string name) =>
        WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(WList, name));

    private bool HasNumberingRunProperty(string name) => !FirstNumberingRunProperties.Child(WList, name).IsNone;

    private void SetNumberingRunToggle(bool value, string name, string? complexScript = null) =>
        EditNumberingRunProperties(properties => {
            properties.RemoveChildren(WList, name);
            if (complexScript != null) properties.RemoveChildren(WList, complexScript);
            if (!value) return;
            AppendNumberingElement(properties, name);
            if (complexScript != null) AppendNumberingElement(properties, complexScript);
        }, create: value);

    private static void WriteNumberingRunValue(OfficeXmlNode properties, string name, string? value) {
        properties.RemoveChildren(WList, name);
        if (value != null) AppendNumberingElement(properties, name).SetAttribute(WList, "val", value);
    }

    private string GetListParagraphStyleId() {
        const string name = "ListParagraph";
        if (_document._ownedModel is not { } model) return _document.UseBuiltInStyle(name);
        if (_document.TryUseBuiltInStyleWithoutSdk(model, name) is { } existing) return existing;

        string? path = WordOwnedSave.RelatedParts(model, WordPackageView.StylesRelationshipType).FirstOrDefault();
        OfficeXmlTree styles;
        if (path == null) {
            const string contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
            path = "/word/styles.xml";
            for (int suffix = 2; model.Package.PartExists(path); suffix++)
                path = "/word/styles" + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            styles = model.Package.CreateXmlPart(path, contentType, WList, "styles");
            model.Package.AddRelationship(model.MainPartName, WordPackageView.StylesRelationshipType, path,
                id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        } else {
            styles = model.Package.GetXml(path);
        }

        // List Paragraph uses Normal from the standard style library. Add only the definitions the list uses.
        OfficeXmlNode root = new OfficeXmlNode(styles, styles.Root);
        EnsureListStyle(root, name);
        EnsureListStyle(root, "Normal");
        model.InvalidateOwnedStyles();
        model.MarkChanged();
        return name;
    }

    private static void EnsureListStyle(OfficeXmlNode root, string id) {
        if (root.WElements("style").Any(style => style.WAttr("styleId") == id)) return;
        byte[] markup = WordEmbeddedMarkup.GetDefaultStyleMarkup(id);
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        OfficeXmlNode style = new OfficeXmlNode(tree, tree.Root);
        style.RemoveAttribute(WList, "default");
        WordParagraph.InsertBeforeTerminalExtension(root, style);
    }

    private static void InitializeNumberingCompatibility(OfficeXmlNode numbering) {
        numbering.SetAttribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable", "w14 w15 w16se w16cid w16 w16cex w16sdtdh wp14");
        numbering.DeclareNamespace("wpc", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas");
        numbering.DeclareNamespace("cx", "http://schemas.microsoft.com/office/drawing/2014/chartex");
        numbering.DeclareNamespace("cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex");
        numbering.DeclareNamespace("cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex");
        numbering.DeclareNamespace("cx3", "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex");
        numbering.DeclareNamespace("cx4", "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex");
        numbering.DeclareNamespace("cx5", "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex");
        numbering.DeclareNamespace("cx6", "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex");
        numbering.DeclareNamespace("cx7", "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex");
        numbering.DeclareNamespace("cx8", "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex");
        numbering.DeclareNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        numbering.DeclareNamespace("aink", "http://schemas.microsoft.com/office/drawing/2016/ink");
        numbering.DeclareNamespace("am3d", "http://schemas.microsoft.com/office/drawing/2017/model3d");
        numbering.DeclareNamespace("o", "urn:schemas-microsoft-com:office:office");
        numbering.DeclareNamespace("oel", "http://schemas.microsoft.com/office/2019/extlst");
        numbering.DeclareNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        numbering.DeclareNamespace("m", "http://schemas.openxmlformats.org/officeDocument/2006/math");
        numbering.DeclareNamespace("v", "urn:schemas-microsoft-com:vml");
        numbering.DeclareNamespace("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
        numbering.DeclareNamespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
        numbering.DeclareNamespace("w10", "urn:schemas-microsoft-com:office:word");
        numbering.DeclareNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
        numbering.DeclareNamespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
        numbering.DeclareNamespace("w15", "http://schemas.microsoft.com/office/word/2012/wordml");
        numbering.DeclareNamespace("w16cex", "http://schemas.microsoft.com/office/word/2018/wordml/cex");
        numbering.DeclareNamespace("w16cid", "http://schemas.microsoft.com/office/word/2016/wordml/cid");
        numbering.DeclareNamespace("w16", "http://schemas.microsoft.com/office/word/2018/wordml");
        numbering.DeclareNamespace("w16sdtdh", "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash");
        numbering.DeclareNamespace("w16se", "http://schemas.microsoft.com/office/word/2015/wordml/symex");
        numbering.DeclareNamespace("wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
        numbering.DeclareNamespace("wpi", "http://schemas.microsoft.com/office/word/2010/wordprocessingInk");
        numbering.DeclareNamespace("wne", "http://schemas.microsoft.com/office/word/2006/wordml");
        numbering.DeclareNamespace("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
    }

    internal void AddList(WordListStyle style) {
        bool created = _document.GetNumberingNode(create: false).IsNone;
        OfficeXmlNode numbering = _document.GetNumberingNode(create: true);
        if (created) InitializeNumberingCompatibility(numbering);
        _document.GetNextNumberingIds(numbering, out _abstractId, out _numberId);

        OfficeXmlNode definition = NewDefinition(WordListStyles.GetDefinitionMarkup(style), _abstractId);
        // Heading numbering links to the styles in this document, including localized style IDs.
        foreach (OfficeXmlNode link in definition.ContentDescendants(WList, "pStyle")) {
            if (link.Attribute(WList, "val") is not { } id) continue;
            string resolved = _document._ownedModel is { } model
                ? model.Styles.FindBuiltInStyleId(id) ?? id
                : _document.ResolveBuiltInStyleId(id);
            link.SetAttribute(WList, "val", resolved);
        }
        WordParagraph.InsertBeforeTerminalExtension(numbering, definition);
        OfficeXmlNode instance = AppendNumberingElement(numbering, "num");
        instance.SetAttribute(WList, "numId", _numberId.ToString(CultureInfo.InvariantCulture));
        AppendNumberingElement(instance, "abstractNumId").SetAttribute(WList, "val", _abstractId.ToString(CultureInfo.InvariantCulture));
        _document.NumberingIdsUsed(numbering, _abstractId, _numberId);
    }

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, OfficeXmlNode> ParsedDefinitions =
        new(StringComparer.Ordinal);

    /// <summary>Copies a built-in numbering template and assigns it a unique identity.</summary>
    private static OfficeXmlNode NewDefinition(string markup, int abstractId) {
        OfficeXmlNode scratch = OfficeXmlNode.None.CreateElement(WList, "numbering");
        OfficeXmlNode definition = scratch.Append(ParsedDefinitions.GetOrAdd(markup, ParseDefinition));
        definition.SetAttribute(WList, "abstractNumId", abstractId.ToString(CultureInfo.InvariantCulture));
        definition.Child(WList, "nsid").SetAttribute(WList, "val", WordListStyles.GenerateNsidValue());
        OfficeXmlNode templateCode = definition.Child(WList, "tmpl");
        if (WordListStyles.IsPlaceholderTemplateCode(templateCode.Attribute(WList, "val")))
            templateCode.SetAttribute(WList, "val", WordListStyles.GenerateNsidValue());
        return definition;
    }

    private static OfficeXmlNode ParseDefinition(string markup) {
        byte[] bytes = Encoding.UTF8.GetBytes(markup);
        OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
        OfficeXmlNode definition = new OfficeXmlNode(tree, tree.Root);
        definition.RemoveAttribute(OfficeXmlNamespaces.Xmlns, "w");
        definition.RemoveAttribute(OfficeXmlNamespaces.Xmlns, "w15");
        foreach (OfficeXmlNode indentation in definition.ContentDescendants(WList, "ind")) {
            if (indentation.Attribute(WList, "start") is not { } start) continue;
            indentation.SetAttribute(WList, "left", start);
            indentation.RemoveAttribute(WList, "start");
        }
        return definition;
    }

    private WordList Clone(OfficeXmlNode referenceParagraph, bool after) {
        OfficeXmlNode originalDefinition = GetAbstractNum();
        OfficeXmlNode numbering = originalDefinition.Parent;
        OfficeXmlNode originalInstance = numbering.WElements("num").First(n => n.WInt32("numId") == _numberId);

        _document.GetNextNumberingIds(numbering, out int newAbstractId, out int newNumberId);

        OfficeXmlNode definition = originalDefinition.Clone();
        definition.SetAttribute(WList, "abstractNumId", newAbstractId.ToString(CultureInfo.InvariantCulture));
        if (!string.IsNullOrEmpty(originalDefinition.Attr(WordXml.W15, "restartNumberingAfterBreak"))) {
            EnsureRestartNumberingCompatibility(numbering);
        }
        WordParagraph.InsertBeforeTerminalExtension(numbering, definition);

        OfficeXmlNode instance = AppendNumberingElement(numbering, "num");
        instance.SetAttribute(WList, "numId", newNumberId.ToString(CultureInfo.InvariantCulture));
        AppendNumberingElement(instance, "abstractNumId").SetAttribute(WList, "val", newAbstractId.ToString(CultureInfo.InvariantCulture));
        foreach (OfficeXmlNode levelOverride in originalInstance.Children(WList, "lvlOverride")) {
            WordParagraph.InsertBeforeTerminalExtension(instance, levelOverride.Clone());
        }
        _document.NumberingIdsUsed(numbering, newAbstractId, newNumberId);
        if (numbering.Tree != null) _document._ownedModel?.MarkChanged();

        WordList clonedList;
        if (_headerFooter != null) {
            clonedList = new WordList(_document, _headerFooter);
        } else if (!_tableCell.IsNone) {
            clonedList = new WordList(_document, _tableCell);
        } else if (_wordParagraph != null) {
            clonedList = new WordList(_document, _wordParagraph, _isToc);
        } else {
            clonedList = new WordList(_document, _isToc);
        }

        clonedList._abstractId = newAbstractId;
        clonedList._numberId = newNumberId;

        OfficeXmlNode currentReference = referenceParagraph;
        WordParagraph? firstInserted = null;
        foreach (WordParagraph item in ListItems) {
            OfficeXmlNode paragraph = item.ParagraphNode.Clone();
            OfficeXmlNode id = paragraph.Child(WList, "pPr").Child(WList, "numPr").Child(WList, "numId");
            if (!id.IsNone) id.SetAttribute(WList, "val", newNumberId.ToString(CultureInfo.InvariantCulture));
            OfficeXmlNode inserted = after
                ? currentReference.InsertAfterSelf(paragraph)
                : currentReference.Parent.InsertBefore(paragraph, currentReference);
            if (after) currentReference = inserted;

            OfficeXmlNode run = inserted.Child(WList, "r");
            if (run.IsNone) run = AppendNumberingElement(inserted, "r");
            WordParagraph wrapper = WordParagraph.Wrap(_document, inserted, run);
            wrapper._list = clonedList;
            wrapper.MarkInlineEdit(inserted);
            clonedList._listItems.Add(wrapper);
            firstInserted ??= wrapper;
        }

        if (firstInserted != null) {
            clonedList._wordParagraph = firstInserted;
        }

        return clonedList;
    }

    private static OfficeXmlNode CreateBulletLevel(char symbol, string fontFamily, OfficeIMO.OfficeColor? color,
        global::OfficeIMO.OfficeLength? fontSize) {
        OfficeXmlNode level = OfficeXmlNode.None.CreateElement(WList, "lvl");
        AppendNumberingElement(level, "start").SetAttribute(WList, "val", "1");
        AppendNumberingElement(level, "numFmt").SetAttribute(WList, "val", "bullet");
        AppendNumberingElement(level, "lvlText").SetAttribute(WList, "val", symbol.ToString());
        AppendNumberingElement(level, "lvlJc").SetAttribute(WList, "val", "left");

        OfficeXmlNode indentation = AppendNumberingElement(AppendNumberingElement(level, "pPr"), "ind");
        indentation.SetAttribute(WList, "left", "720");
        indentation.SetAttribute(WList, "hanging", "360");

        OfficeXmlNode properties = AppendNumberingElement(level, "rPr");
        if (!string.IsNullOrEmpty(fontFamily)) {
            OfficeXmlNode fonts = AppendNumberingElement(properties, "rFonts");
            fonts.SetAttribute(WList, "ascii", fontFamily);
            fonts.SetAttribute(WList, "hAnsi", fontFamily);
        }
        if (color.HasValue) AppendNumberingElement(properties, "color").SetAttribute(WList, "val", color.Value.ToRgbHex());
        if (fontSize.HasValue) {
            string size = checked((int)fontSize.Value.ToHalfPoints()).ToString(CultureInfo.InvariantCulture);
            AppendNumberingElement(properties, "sz").SetAttribute(WList, "val", size);
            AppendNumberingElement(properties, "szCs").SetAttribute(WList, "val", size);
        }
        return level;
    }

    /// <summary>
    /// Replaces the underlying abstract numbering definition while keeping the current numbering instance.
    /// </summary>
    /// <param name="newAbstract">The new abstract numbering definition.</param>
    private void ReplaceAbstractNum(OfficeXmlNode newAbstract) {
        OfficeXmlNode oldAbstract = GetAbstractNum();
        if (oldAbstract.IsNone) return;

        List<OfficeXmlNode> oldLevels = oldAbstract.Children(WList, "lvl").ToList();
        List<OfficeXmlNode> newLevels = newAbstract.Children(WList, "lvl").ToList();
        for (int index = 0; index < Math.Min(oldLevels.Count, newLevels.Count); index++) {
            OfficeXmlNode oldIndent = oldLevels[index].Child(WList, "pPr").Child(WList, "ind");
            if (oldIndent.IsNone) continue;

            OfficeXmlNode newLevel = newLevels[index];
            OfficeXmlNode properties = newLevel.Child(WList, "pPr");
            if (properties.IsNone) properties = AppendNumberingElement(newLevel, "pPr");
            OfficeXmlNode indentation = properties.Child(WList, "ind");
            if (indentation.IsNone) {
                WordParagraph.InsertBeforeTerminalExtension(properties, oldIndent.Clone());
            } else {
                indentation.SetAttribute(WList, "left", oldIndent.Attribute(WList, "left"));
                indentation.SetAttribute(WList, "hanging", oldIndent.Attribute(WList, "hanging"));
            }
        }

        OfficeXmlNode numbering = oldAbstract.Parent;
        numbering.InsertBefore(newAbstract, oldAbstract);
        oldAbstract.Remove();
        WordListNumberingResolver.InvalidateNumbering(numbering.SdkElement);
        if (numbering.Tree != null) _document._ownedModel?.MarkChanged();
    }

    private static char GetBulletSymbol(WordListLevelKind kind) {
        return kind switch {
            WordListLevelKind.Bullet => '\u2022',
            WordListLevelKind.BulletSquareSymbol => '\u25A0',
            WordListLevelKind.BulletBlackCircle => '\u25CF',
            WordListLevelKind.BulletDiamondSymbol => '\u25C6',
            WordListLevelKind.BulletArrowSymbol => '\u25BA',
            WordListLevelKind.BulletSolidRound => '·',
            WordListLevelKind.BulletOpenCircle => 'o',
            WordListLevelKind.BulletSquare2 => '■',
            WordListLevelKind.BulletSquare => '§',
            WordListLevelKind.BulletClubs => 'v',
            WordListLevelKind.BulletArrow => 'Ø',
            WordListLevelKind.BulletDiamond => '¨',
            WordListLevelKind.BulletCheckmark => 'ü',
            _ => throw new ArgumentOutOfRangeException(nameof(kind), "Only bullet kinds are supported")
        };
    }

    private static void EnsureRestartNumberingCompatibility(OfficeXmlNode numbering) {
        const string prefix = "w15";
        const int mc = OfficeXmlNamespaces.MarkupCompatibility;
        string? ignorable = numbering.Attribute(mc, "Ignorable");
        if (WordXmlNodes.LookupNamespace(numbering, prefix) == null) numbering.DeclareNamespace(prefix, WordXml.W15);
        if (ignorable?.Split(' ').Contains(prefix) == true) return;
        numbering.SetAttribute(mc, "Ignorable", string.IsNullOrEmpty(ignorable) ? prefix : ignorable + " " + prefix);
    }
}
