using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.TestSupport.OpenXml;

/// <summary>
/// Reads and edits the markup of a Word document's parts in tests without moving the document onto the Open XML SDK.
/// A read returns the part's root as the SDK types parse it: a detached copy while the document is on OfficeIMO's own
/// package, the live element once it is on the SDK. Changes to a copy do not reach the document; edits go through the
/// <c>Edit</c> methods, which write the changed markup back into the part.
/// </summary>
internal static class WordPartXml {
    internal static W.Document Document(WordDocument document) =>
        Read(MainOf(document), xml => new W.Document(xml)) ?? throw new InvalidOperationException("The document has no main part.");

    internal static W.Body Body(WordDocument document) =>
        Document(document).Body ?? throw new InvalidOperationException("The document has no body.");

    internal static W.Styles Styles(WordDocument document) =>
        StylesOrNull(document) ?? throw new InvalidOperationException("The document has no styles part.");

    internal static W.Styles? StylesOrNull(WordDocument document) =>
        Read(Related(document, WordPackageView.StylesRelationshipType), xml => new W.Styles(xml));

    internal static W.Numbering? Numbering(WordDocument document) =>
        Read(Related(document, WordPackageView.NumberingRelationshipType), xml => new W.Numbering(xml));

    internal static W.Settings? Settings(WordDocument document) =>
        Read(Related(document, WordPackageView.SettingsRelationshipType), xml => new W.Settings(xml));

    internal static W.Fonts? Fonts(WordDocument document) =>
        Read(Related(document, WordPackageView.FontTableRelationshipType), xml => new W.Fonts(xml));

    internal static W.Footnotes? Footnotes(WordDocument document) =>
        Read(Related(document, WordPackageView.FootnotesRelationshipType), xml => new W.Footnotes(xml));

    internal static W.Endnotes? Endnotes(WordDocument document) =>
        Read(Related(document, WordPackageView.EndnotesRelationshipType), xml => new W.Endnotes(xml));

    internal static W.Comments? Comments(WordDocument document) =>
        Read(Related(document, WordPackageView.CommentsRelationshipType), xml => new W.Comments(xml));

    internal static A.Theme? Theme(WordDocument document) =>
        Read(Related(document, WordPackageView.ThemeRelationshipType), xml => new A.Theme(xml));

    /// <summary>The headers of the main part, in relationship order.</summary>
    internal static IReadOnlyList<W.Header> Headers(WordDocument document) =>
        RelatedAll(document, WordPackageView.HeaderRelationshipType).Select(part => Read(part, xml => new W.Header(xml))!).ToList();

    /// <summary>The footers of the main part, in relationship order.</summary>
    internal static IReadOnlyList<W.Footer> Footers(WordDocument document) =>
        RelatedAll(document, WordPackageView.FooterRelationshipType).Select(part => Read(part, xml => new W.Footer(xml))!).ToList();

    internal static void EditDocument(WordDocument document, Action<W.Document> edit) {
        if (document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
        Edit(document, MainOf(document), xml => new W.Document(xml), edit);
        document.InvalidateOwnedRunningStories();
    }

    /// <summary>The section's <c>w:sectPr</c> as the SDK types parse it.</summary>
    internal static W.SectionProperties SectionProperties(WordSection section) {
        OfficeXmlNode node = section.SectionNode;
        if (node.SdkElement is W.SectionProperties live) return live;
        if (!node.Exists) throw new InvalidOperationException("The section has no section properties.");
        return new W.SectionProperties(Encoding.UTF8.GetString(node.OuterXml()));
    }

    internal static void EditSectionProperties(WordSection section, Action<W.SectionProperties> edit) {
        OfficeXmlNode node = section.SectionNode;
        if (node.SdkElement is W.SectionProperties live) {
            edit(live);
            return;
        }
        EditNode(section._document, section.EditSectionNode(), xml => new W.SectionProperties(xml), edit);
        section.InvalidateOwnedStories();
    }

    internal static void EditBody(WordDocument document, Action<W.Body> edit) =>
        EditDocument(document, root => edit(root.Body ?? throw new InvalidOperationException("The document has no body.")));

    internal static void EditStyles(WordDocument document, Action<W.Styles> edit) {
        Edit(document, Related(document, WordPackageView.StylesRelationshipType), xml => new W.Styles(xml), edit);
        document._ownedModel?.InvalidateOwnedStyles();
        document.InvalidateBuiltInStyleIndex();
    }

    internal static void EditNumbering(WordDocument document, Action<W.Numbering> edit) =>
        Edit(document, Related(document, WordPackageView.NumberingRelationshipType), xml => new W.Numbering(xml), edit);

    internal static void EditSettings(WordDocument document, Action<W.Settings> edit) =>
        Edit(document, Related(document, WordPackageView.SettingsRelationshipType), xml => new W.Settings(xml), edit);

    internal static void EditFonts(WordDocument document, Action<W.Fonts> edit) =>
        Edit(document, Related(document, WordPackageView.FontTableRelationshipType), xml => new W.Fonts(xml), edit);

    internal static void EditFootnotes(WordDocument document, Action<W.Footnotes> edit) =>
        Edit(document, Related(document, WordPackageView.FootnotesRelationshipType), xml => new W.Footnotes(xml), edit);

    internal static void EditEndnotes(WordDocument document, Action<W.Endnotes> edit) =>
        Edit(document, Related(document, WordPackageView.EndnotesRelationshipType), xml => new W.Endnotes(xml), edit);

    internal static void EditTheme(WordDocument document, Action<A.Theme> edit) =>
        Edit(document, Related(document, WordPackageView.ThemeRelationshipType), xml => new A.Theme(xml), edit);

    /// <summary>The main document part's view, for relationship lookups and the engine's own part helpers.</summary>
    internal static WordPartView MainPart(WordDocument document) =>
        MainOf(document) ?? throw new InvalidOperationException("The document has no main part.");

    /// <summary>The part a relationship of the main part targets, read as the SDK types parse it.</summary>
    internal static T? PartById<T>(WordDocument document, string relationshipId, Func<string, T> parse) where T : OpenXmlElement =>
        Read(MainPart(document).GetPartById(relationshipId), parse);

    /// <summary>
    /// Adds an XML part related from the main part, named <paramref name="namePrefix"/> plus the first free number, and
    /// returns the relationship id.
    /// </summary>
    internal static string AddPart(WordDocument document, string relationshipType, string contentType, string namePrefix, string markup) {
        if (document._ownedModel == null) throw new InvalidOperationException("The document is held by the Open XML SDK.");
        WordPartView main = MainPart(document);
        OfficeOpcEditablePackage package = main.Package.OwnedPackage;
        string partName = namePrefix + ".xml";
        for (int index = 1; package.PartExists(partName); index++) partName = namePrefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
        byte[] content = Encoding.UTF8.GetBytes(markup);
        using (OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
            package.CreateBinaryPart(partName, contentType, content);
            string id = package.AddRelationship(main.PartName, relationshipType, partName,
                id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
            edit.Commit();
            document._ownedModel.MarkChanged();
            return id;
        }
    }

    /// <summary>Adds a header part holding <paramref name="header"/> and returns its relationship id.</summary>
    internal static string AddHeader(WordDocument document, W.Header? header = null) => AddPart(document, WordPackageView.HeaderRelationshipType,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", "/word/header", (header ?? new W.Header()).OuterXml);

    /// <summary>Adds a footer part holding <paramref name="footer"/> and returns its relationship id.</summary>
    internal static string AddFooter(WordDocument document, W.Footer? footer = null) => AddPart(document, WordPackageView.FooterRelationshipType,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", "/word/footer", (footer ?? new W.Footer()).OuterXml);

    private static WordPartView? MainOf(WordDocument document) => WordPackageView.For(document).Main;

    private static WordPartView? Related(WordDocument document, string relationshipType) =>
        MainOf(document)?.FirstPart(relationshipType);

    private static IEnumerable<WordPartView> RelatedAll(WordDocument document, string relationshipType) =>
        MainOf(document)?.Parts(relationshipType) ?? Enumerable.Empty<WordPartView>();

    private static T? Read<T>(WordPartView? part, Func<string, T> parse) where T : OpenXmlElement {
        if (part == null) return null;
        // On the SDK, the live root: the part view reads a part the SDK hasn't loaded from its bytes, a copy edits can't reach.
        if (part.SdkPart != null && WordPackageView.SdkRootElement(part.SdkPart) is T sdk) return sdk;
        OfficeXmlNode root = part.Root;
        if (root.SdkElement is T live) return live;
        return root.Exists ? parse(Encoding.UTF8.GetString(root.OuterXml())) : null;
    }

    /// <summary>Any part's root as the SDK types parse it; see <see cref="WordPackageXml"/> for finding parts.</summary>
    internal static T? ReadPart<T>(WordPartView part, Func<string, T> parse) where T : OpenXmlElement => Read(part, parse);

    /// <summary>Applies <paramref name="edit"/> to any part's root and writes the result back.</summary>
    internal static void EditPart<T>(WordDocument document, WordPartView part, Func<string, T> parse, Action<T> edit) where T : OpenXmlElement =>
        Edit(document, part, parse, edit);

    private static void Edit<T>(WordDocument document, WordPartView? part, Func<string, T> parse, Action<T> edit) where T : OpenXmlElement {
        if (part == null) throw new InvalidOperationException("The document has no such part.");
        if (part.SdkPart != null && WordPackageView.SdkRootElement(part.SdkPart) is T sdk) {
            edit(sdk);
            return;
        }
        OfficeXmlNode root = part.Root;
        if (root.SdkElement is T live) {
            edit(live);
            return;
        }
        if (!root.Exists) throw new InvalidOperationException($"The part {part.PartName} has no markup.");
        EditNode(document, root, parse, edit);
    }

    internal static void EditNode<T>(WordDocument document, OfficeXmlNode root, Func<string, T> parse, Action<T> edit) where T : OpenXmlElement {
        string original = Encoding.UTF8.GetString(root.OuterXml());
        T copy = parse(original);
        edit(copy);

        OfficeXmlTree tree = root.Tree!;
        byte[] markup = Encoding.UTF8.GetBytes(KeepTableLooks(original, parse(original).OuterXml, KeepIndentationNames(original, copy.OuterXml)));
        OfficeXmlTree parsed = OfficeXmlTree.Parse(markup, markup.Length, tree.Namespaces);
        var edited = new OfficeXmlNode(parsed, parsed.Root);
        DeclareNamespaces(edited, root);
        Sync(edited, root);
        // Markup written past the API may carry bookmark, comment or drawing ids the document has not handed out.
        document.InvalidateIdentifierState();
        document._ownedModel?.MarkChanged();
    }

    private static readonly Regex IndentationTag = new("<w:ind\\b[^>]*>", RegexOptions.CultureInvariant);
    private static readonly Regex IndentationSide = new("\\bw:(start|end)(Chars)?=", RegexOptions.CultureInvariant);

    /// <summary>
    /// An SDK element built from markup writes <c>w:ind</c>'s <c>w:left</c> and <c>w:right</c> back as <c>w:start</c> and
    /// <c>w:end</c> once it is parsed, which a package opened through the SDK does not do. Indents keep the names the
    /// part used unless it already used <c>w:start</c> or <c>w:end</c>.
    /// </summary>
    private static string KeepIndentationNames(string original, string edited) {
        if (IndentationTag.Matches(original).Cast<Match>().Any(tag => IndentationSide.IsMatch(tag.Value))) return edited;
        return IndentationTag.Replace(edited, tag => IndentationSide.Replace(tag.Value,
            side => "w:" + (side.Groups[1].Value == "start" ? "left" : "right") + side.Groups[2].Value + "="));
    }

    private static readonly Regex TableLookTag = new("<w:tblLook\\b[^>]*>", RegexOptions.CultureInvariant);

    /// <summary>
    /// The SDK copy turns expanded table look attributes (<c>w:firstRow</c> and the rest) into a packed <c>w:val</c>
    /// that means something else, since expanded attributes default the flags they leave out to on. Puts the original
    /// table looks the edit left as they were.
    /// </summary>
    private static string KeepTableLooks(string original, string unedited, string edited) {
        List<string> looks = TableLookTag.Matches(original).Cast<Match>().Select(tag => tag.Value).ToList();
        List<string> parsed = TableLookTag.Matches(unedited).Cast<Match>().Select(tag => tag.Value).ToList();
        if (looks.Count == 0 || parsed.Count != looks.Count || TableLookTag.Matches(edited).Count != looks.Count) return edited;
        int index = 0;
        return TableLookTag.Replace(edited, tag => {
            int current = index++;
            return tag.Value == parsed[current] ? looks[current] : tag.Value;
        });
    }

    /// <summary>
    /// Makes <paramref name="target"/> match <paramref name="source"/>. Children whose names line up keep their identity
    /// and are matched recursively, so wrappers the document already handed out (paragraphs, runs, the section
    /// properties) stay attached; only inserted and removed children change.
    /// </summary>
    private static void Sync(OfficeXmlNode source, OfficeXmlNode target) {
        CopyAttributes(source, target);
        List<OfficeXmlNode> sourceChildren = source.Elements().ToList();
        List<OfficeXmlNode> targetChildren = target.Elements().ToList();
        if (sourceChildren.Count == 0 && targetChildren.Count == 0) {
            if (source.InnerText != target.InnerText) target.SetInnerText(source.InnerText);
            SyncGap(source, target, leading: false);
            return;
        }
        if (sourceChildren.Count == 0 || targetChildren.Count == 0) {
            while (target.FirstChild is { Exists: true } child) child.Remove();
            if (sourceChildren.Count == 0) {
                if (source.InnerText.Length != 0) target.SetInnerText(source.InnerText);
                SyncGap(source, target, leading: false);
                return;
            }
        }
        // Children are aligned by name along their longest common subsequence, so elements the edit kept keep their
        // identity even when siblings were inserted or removed around them.
        int n = sourceChildren.Count, m = targetChildren.Count;
        var common = new int[n + 1, m + 1];
        for (int i = n - 1; i >= 0; i--) {
            for (int j = m - 1; j >= 0; j--) {
                common[i, j] = SameName(sourceChildren[i], targetChildren[j])
                    ? common[i + 1, j + 1] + 1
                    : Math.Max(common[i + 1, j], common[i, j + 1]);
            }
        }
        var matched = new List<(OfficeXmlNode Source, OfficeXmlNode Target)>();
        int si = 0, ti = 0;
        while (si < n || ti < m) {
            if (si < n && ti < m && SameName(sourceChildren[si], targetChildren[ti]) && common[si, ti] == common[si + 1, ti + 1] + 1) {
                matched.Add((sourceChildren[si++], targetChildren[ti++]));
            } else if (si < n && (ti == m || common[si + 1, ti] >= common[si, ti + 1])) {
                OfficeXmlNode inserted = ti < m ? target.InsertBefore(sourceChildren[si], targetChildren[ti]) : target.Append(sourceChildren[si]);
                SyncGap(sourceChildren[si++], inserted, leading: true);
            } else {
                targetChildren[ti++].Remove();
            }
        }
        foreach ((OfficeXmlNode from, OfficeXmlNode to) in matched) {
            SyncGap(from, to, leading: true);
            Sync(from, to);
        }
        SyncGap(source, target, leading: false);
    }

    /// <summary>
    /// Carries the comments and processing instructions written before a child, or before an element's end tag, across
    /// the edit. Gaps that differ only in whitespace stay as they were, so formatting of untouched markup is kept.
    /// </summary>
    private static void SyncGap(OfficeXmlNode source, OfficeXmlNode target, bool leading) {
        byte[]? from = source.Tree!.MarkupGap(source.Node, leading);
        byte[]? to = target.Tree!.MarkupGap(target.Node, leading);
        if (Markup(from) == Markup(to)) return;
        target.Tree.SetMarkupGap(target.Node, leading, from);

        static string Markup(byte[]? gap) => gap == null ? string.Empty
            : string.Concat(Encoding.UTF8.GetString(gap).Where(character => !char.IsWhiteSpace(character)));
    }

    private static bool SameName(OfficeXmlNode a, OfficeXmlNode b) => a.NamespaceId == b.NamespaceId && a.LocalName == b.LocalName;

    private static void CopyAttributes(OfficeXmlNode source, OfficeXmlNode target) {
        OfficeXmlTree tree = target.Tree!;
        foreach (OfficeXmlAttribute attribute in target.Attributes().ToList()) {
            target.RemoveAttribute(Namespace(tree, attribute.NamespaceUri), attribute.LocalName);
        }
        foreach (OfficeXmlAttribute attribute in source.Attributes()) {
            target.SetAttribute(Namespace(tree, attribute.NamespaceUri), attribute.LocalName, attribute.Value);
        }
    }

    private static void DeclareNamespaces(OfficeXmlNode source, OfficeXmlNode target) {
        var declared = new HashSet<string>(Declarations(target).Select(declaration => declaration.Key), StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> declaration in Declarations(source)) {
            if (declared.Add(declaration.Key)) target.DeclareNamespace(declaration.Key, declaration.Value);
        }
    }

    private static IEnumerable<KeyValuePair<string, string>> Declarations(OfficeXmlNode element) {
        OfficeXmlTree tree = element.Tree!;
        int count = tree.AttributeCountOf(element.Node);
        for (int index = 0; index < count; index++) {
            tree.GetAttributeAt(element.Node, index, out int namespaceId, out string prefix, out string uri);
            if (namespaceId == OfficeXmlNamespaces.Xmlns && prefix != "xmlns") yield return new KeyValuePair<string, string>(prefix, uri);
        }
    }

    private static int Namespace(OfficeXmlTree tree, string uri) =>
        uri.Length == 0 ? OfficeXmlNamespaces.None : tree.Namespaces.GetId(uri, out _);
}
