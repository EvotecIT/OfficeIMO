using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>How paragraphs, tables, notes, comments and definitions correspond between versions of a document.</summary>
internal sealed class WordMergeFormat : OfficePackageMergeFormat {
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace W14Name = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XName ParagraphIdName = W14Name + "paraId";
    private static readonly XName Id = W + "id";

    private static readonly HashSet<string> Containers = new(StringComparer.Ordinal) {
        "document", "body", "tbl", "tr", "tc", "sdt", "sdtContent", "styles", "numbering", "footnotes", "endnotes", "footnote", "endnote",
        "comments", "settings", "commentsEx", "commentsIds", "commentsExtensible", "people"
    };
    private static readonly HashSet<string> IgnoredElements = new(StringComparer.Ordinal) { "proofErr", "lastRenderedPageBreak", "rsids", "rsid", "proofState", "zoom", "docId" };
    /// <summary>The elements whose number another element refers to; every other number only tells revisions or bookmarks apart.</summary>
    private static readonly HashSet<string> Numbered = new(StringComparer.Ordinal) {
        "footnote", "endnote", "comment", "footnoteReference", "endnoteReference", "commentReference", "commentRangeStart", "commentRangeEnd"
    };
    private static readonly string[] SinglePartTypes = {
        "styles", "numbering", "settings", "theme", "footnotes", "endnotes", "comments", "commentsExtended", "commentsIds", "commentsExtensible", "people"
    };

    /// <summary>The paragraphs of the common version that both others still know by identifier; empty when one of them dropped the identifiers.</summary>
    private readonly HashSet<string> _paragraphs = new(StringComparer.OrdinalIgnoreCase);

    internal override bool IsContainer(XElement element) => Containers.Contains(element.Name.LocalName);

    internal override string? IdentityOf(XElement element) {
        switch (element.Name.LocalName) {
            case "p" or "tr":
                return (string?)element.Attribute(ParagraphIdName) is { } id && _paragraphs.Contains(id) ? id.ToUpperInvariant() : null;
            case "style":
                return (string?)element.Attribute(W + "styleId");
            case "abstractNum":
                return (string?)element.Attribute(W + "abstractNumId");
            case "num":
                return (string?)element.Attribute(W + "numId");
            case "footnote" or "endnote" or "comment":
                return (string?)element.Attribute(Id);
            case "sdt":
                return (string?)element.Element(W + "sdtPr")?.Element(Id)?.Attribute(W + "val");
            case "commentEx" or "commentId" or "commentExtensible":
                return element.Attributes().FirstOrDefault(static attribute => attribute.Name.LocalName is "paraId" or "durableId")?.Value;
            case "person":
                return element.Attributes().FirstOrDefault(static attribute => attribute.Name.LocalName == "author")?.Value;
            default:
                return null;
        }
    }

    internal override long? OrderOf(XElement parent, XElement child) => parent.Name != W + "numbering" ? null : child.Name.LocalName switch {
        "numPicBullet" => 0,
        "abstractNum" => 1,
        "num" => 2,
        _ => 3
    };

    // The order of definitions, notes and comments says nothing; where text stands does.
    internal override bool KeepsBothAdditions(XElement parent) =>
        parent.Name.LocalName is "styles" or "footnotes" or "endnotes" or "comments" or "commentsEx" or "commentsIds" or "commentsExtensible" or "people";

    internal override bool IsIgnored(XElement element) => IgnoredElements.Contains(element.Name.LocalName);

    internal override bool IsIgnored(XAttribute attribute) {
        string name = attribute.Name.LocalName;
        if (name.StartsWith("rsid", StringComparison.Ordinal) || name is "paraId" or "textId" or "anchorId" or "editId") return attribute.Parent?.Name.LocalName is not ("commentEx" or "commentId");
        if (attribute.Name == Id) return !Numbered.Contains(attribute.Parent!.Name.LocalName);
        return name == "id" && attribute.Parent!.Name.LocalName == "docPr";
    }

    internal override bool IsIgnoredRelationship(string type) => type is "fontTable" or "webSettings" or "stylesWithEffects" or "printerSettings" or "thumbnail";

    internal override void Normalize(OfficeMergeVersion version, string part, XElement root) {
        // Word leaves the last cursor position as a bookmark.
        foreach (XElement start in root.Descendants(W + "bookmarkStart").Where(static bookmark => (string?)bookmark.Attribute(W + "name") == "_GoBack").ToList()) {
            string? id = (string?)start.Attribute(Id);
            foreach (XElement end in root.Descendants(W + "bookmarkEnd").Where(end => (string?)end.Attribute(Id) == id).ToList()) end.Remove();
            start.Remove();
        }
    }

    /// <summary>The line above the first notes of both versions stays the local one.</summary>
    internal override bool? MergeFacets(OfficePackageMerge merge, (string Ancestor, string Local, string Incoming) parts, XElement? ancestor, XElement local, XElement incoming, Func<XElement> import) =>
        ancestor == null && local.Name.LocalName is "footnote" or "endnote" && local.Attribute(W + "type") != null ? true : null;

    /// <summary>Word cuts a run wherever the editing session changed, so text is compared across runs of the same formatting.</summary>
    internal override OfficeMergeHash? ReplaceMeaning(OfficeMergeVersion version, string part, XElement element) {
        if (element.Name != W + "p") return null;
        OfficeMergeHash hash = OfficeMergeHash.Start.Add("p");
        OfficeMergeHash? format = null;
        foreach (XElement child in element.Elements()) {
            if (IsIgnored(child)) continue;
            if (child.Name != W + "r") {
                format = null;
                hash = hash.Add(1).Add(version.Hash(part, child));
                continue;
            }
            XElement? properties = child.Element(W + "rPr");
            OfficeMergeHash own = properties == null ? OfficeMergeHash.Start : version.Hash(part, properties);
            if (format != own) hash = hash.Add(2).Add(own);
            format = own;
            foreach (XElement content in child.Elements()) {
                if (content == properties || IsIgnored(content)) continue;
                if (content.Name != W + "t") hash = hash.Add(3).Add(version.Hash(part, content));
                else foreach (char character in content.Value) hash = hash.Add(0x100UL + character);
            }
        }
        return hash;
    }

    // ---- Correspondence --------------------------------------------------------------------------------------------

    internal override void Prepare(OfficePackageMerge merge) {
        (string a, string l, string i) = (merge.Ancestor.MainPart, merge.Local.MainPart, merge.Incoming.MainPart);
        HashSet<string> mine = ParagraphIds(merge.Local, l), theirs = ParagraphIds(merge.Incoming, i);
        HashSet<string> known = ParagraphIds(merge.Ancestor, a);
        if (known.Overlaps(mine) && known.Overlaps(theirs)) _paragraphs.UnionWith(known);

        foreach (string type in SinglePartTypes) merge.AlignSingle(type, type, a, l, i, bothNew: type is not ("settings" or "theme"));
        foreach (string type in new[] { "footnotes", "endnotes", "comments" }) {
            string item = type.Substring(0, type.Length - 1);
            Renumber(merge, type, item, TextKey, (root, map) => Replace(root, map, element => element.Name == W + item || element.Name == W + (item + "Reference")
                || item == "comment" && (element.Name == W + "commentRangeStart" || element.Name == W + "commentRangeEnd"), Id));
        }
        Renumber(merge, "numbering", "abstractNum", static element => (string?)element.Element(W + "nsid")?.Attribute(W + "val"), static (root, map) => {
            Replace(root, map, static element => element.Name == W + "abstractNum", W + "abstractNumId");
            Replace(root, map, static element => element.Name == W + "abstractNumId", W + "val");
        }, W + "abstractNumId");
        Renumber(merge, "numbering", "num", static _ => null, static (root, map) => {
            Replace(root, map, static element => element.Name == W + "num", W + "numId");
            Replace(root, map, static element => element.Name == W + "numId", W + "val");
        }, W + "numId");
        AlignBookmarks(merge.Ancestor.Root(a)!, merge.Local.Root(l)!, merge.Incoming.Root(i)!);
    }

    private static HashSet<string> ParagraphIds(OfficeMergeVersion version, string part) => new(version.Root(part)!.Descendants()
        .Select(static element => (string?)element.Attribute(ParagraphIdName)).Where(static id => id != null).Select(static id => id!), StringComparer.OrdinalIgnoreCase);

    private static string? TextKey(XElement element) {
        string? paragraph = element.Descendants(W + "p").Select(static item => (string?)item.Attribute(ParagraphIdName)).FirstOrDefault();
        return paragraph ?? element.Value;
    }

    /// <summary>
    /// Word numbers notes and lists again when it saves. Both versions get the ancestor's numbers back, and what is new in
    /// each gets a number the other doesn't use.
    /// </summary>
    private static void Renumber(OfficePackageMerge merge, string type, string item, Func<XElement, string?> key, Action<XElement, Dictionary<string, string>> replace, XName? idName = null) {
        XName name = idName ?? Id;
        List<XElement> Items(OfficeMergeVersion version) => version.Single(version.MainPart, type) is { } part && version.Root(part) is { } root
            ? root.Elements(W + item).Where(element => element.Attribute(name) != null).ToList() : new List<XElement>();
        List<XElement> ancestor = Items(merge.Ancestor), local = Items(merge.Local), incoming = Items(merge.Incoming);
        var used = new HashSet<string>(ancestor.Concat(local).Concat(incoming).Select(element => (string)element.Attribute(name)!), StringComparer.Ordinal);
        Dictionary<string, XElement> byId = First(ancestor, element => (string?)element.Attribute(name));
        Dictionary<string, XElement> byKey = First(ancestor, key);

        var mine = new HashSet<string>(StringComparer.Ordinal);
        Apply(merge.Local, Map(local, taken: null), merge);
        Apply(merge.Incoming, Map(incoming, mine), null);

        Dictionary<string, string> Map(List<XElement> items, HashSet<string>? taken) {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            var claimed = new HashSet<string>(StringComparer.Ordinal);
            var rest = new List<XElement>();
            foreach (XElement element in items) {
                string id = (string)element.Attribute(name)!;
                // Both versions have the lines above their first notes, which Word adds by itself.
                if (ancestor.Count == 0 && (string?)element.Attribute(W + "type") is { } kind) {
                    string shared = (string?)local.FirstOrDefault(other => (string?)other.Attribute(W + "type") == kind)?.Attribute(name) ?? id;
                    if (claimed.Add(shared)) {
                        map[id] = shared;
                        continue;
                    }
                }
                if (key(element) is { } text && byKey.TryGetValue(text, out XElement? same)) {
                    string target = byId.TryGetValue(id, out XElement? own) && key(own) == text ? id : (string)same.Attribute(name)!;
                    if (claimed.Add(target)) {
                        map[id] = target;
                        continue;
                    }
                }
                rest.Add(element);
            }
            foreach (XElement element in rest) {
                string id = (string)element.Attribute(name)!;
                bool identified = element.Descendants(W + "p").Any(static paragraph => paragraph.Attribute(ParagraphIdName) != null)
                    && byId.TryGetValue(id, out XElement? own) && own.Descendants(W + "p").Any(static paragraph => paragraph.Attribute(ParagraphIdName) != null);
                string target = id;
                if (byId.ContainsKey(id) ? identified || !claimed.Add(id) : taken?.Contains(id) == true && !SameAddition(element, id)) target = Free();
                map[id] = target;
                if (taken == null) mine.Add(target);
            }
            return map;
        }

        // The same edit in both versions, such as one both already took over, stays one addition.
        bool SameAddition(XElement element, string id) {
            XElement? other = local.FirstOrDefault(candidate => (string?)candidate.Attribute(name) == id);
            return other != null && XNode.DeepEquals(other, element) && (item == "abstractNum" || UseOf(merge.Local, id) == UseOf(merge.Incoming, id));
        }

        string? UseOf(OfficeMergeVersion version, string id) => version.Root(version.MainPart)!.Descendants()
            .FirstOrDefault(element => element.Name == W + (item + "Reference") && (string?)element.Attribute(Id) == id || element.Name == W + "numId" && item == "num" && (string?)element.Attribute(W + "val") == id)?
            .Ancestors(W + "p").FirstOrDefault()?.Value;

        string Free() {
            int next = 1;
            while (!used.Add(next.ToString(CultureInfo.InvariantCulture))) next++;
            return next.ToString(CultureInfo.InvariantCulture);
        }

        void Apply(OfficeMergeVersion version, Dictionary<string, string> map, OfficePackageMerge? changed) {
            if (map.All(static entry => entry.Key == entry.Value)) return;
            foreach (string part in version.Package.PartNames.ToArray()) {
                if (version.Package.GetContentType(part)?.Contains("wordprocessingml") != true || version.Root(part) is not { } root) continue;
                replace(root, map);
                if (part == version.MainPart || version.IsAligned(part)) changed?.MarkChanged(part);
                else if (changed != null) version.Save(part);
            }
        }

        static Dictionary<string, XElement> First(List<XElement> items, Func<XElement, string?> key) {
            var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (XElement element in items) if (key(element) is { } value && !result.ContainsKey(value)) result.Add(value, element);
            return result;
        }
    }

    private static void Replace(XElement root, Dictionary<string, string> map, Func<XElement, bool> applies, XName attribute) {
        foreach (XElement element in root.DescendantsAndSelf().Where(applies)) {
            if ((string?)element.Attribute(attribute) is { } value && map.TryGetValue(value, out string? target)) element.SetAttributeValue(attribute, target);
        }
    }

    /// <summary>A bookmark is known by its name. Its number only joins its two ends, which can be in different paragraphs.</summary>
    private static void AlignBookmarks(XElement ancestor, XElement local, XElement incoming) {
        var byName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        int next = 0;
        foreach (XElement start in local.Descendants(W + "bookmarkStart").Concat(ancestor.Descendants(W + "bookmarkStart"))) {
            if ((string?)start.Attribute(W + "name") is { } name && (string?)start.Attribute(Id) is { } id && !byName.ContainsKey(name)) byName.Add(name, id);
        }
        foreach (XElement element in ancestor.Descendants().Concat(local.Descendants()).Concat(incoming.Descendants())) {
            if (element.Name.LocalName.StartsWith("bookmark", StringComparison.Ordinal) && int.TryParse((string?)element.Attribute(Id), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id >= next) next = id + 1;
        }
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (XElement start in incoming.Descendants(W + "bookmarkStart")) {
            if ((string?)start.Attribute(Id) is not { } id || map.ContainsKey(id)) continue;
            map.Add(id, (string?)start.Attribute(W + "name") is { } name && byName.TryGetValue(name, out string? known) ? known : next++.ToString(CultureInfo.InvariantCulture));
        }
        Replace(incoming, map, static element => element.Name == W + "bookmarkStart" || element.Name == W + "bookmarkEnd", Id);
    }

    // ---- Results ---------------------------------------------------------------------------------------------------

    internal override void Finish(OfficePackageMerge merge) {
        XElement document = merge.Local.Root(merge.Local.MainPart)!;
        // A note, comment, list or style that one version removed can't be used by text the other added.
        Check("footnotes", "footnote", Id, W + "footnoteReference", Id);
        Check("endnotes", "endnote", Id, W + "endnoteReference", Id);
        Check("comments", "comment", Id, W + "commentReference", Id);
        Check("numbering", "num", W + "numId", W + "numId", W + "val");
        foreach (string style in new[] { "pStyle", "rStyle", "tblStyle" }) Check("styles", "style", W + "styleId", W + style, W + "val");

        // Word expects each drawing to have a number of its own.
        var numbers = new HashSet<string>(StringComparer.Ordinal);
        long next = 1;
        foreach (XAttribute number in document.Descendants().Where(static element => element.Name.LocalName == "docPr").Select(static element => element.Attribute("id")).Where(static id => id != null).ToList()!) {
            if (numbers.Add(number.Value) || !IsNewDuplicate(merge, number.Value)) continue;
            while (!numbers.Add(next.ToString(CultureInfo.InvariantCulture))) next++;
            number.Value = next.ToString(CultureInfo.InvariantCulture);
            merge.MarkChanged(merge.Local.MainPart);
        }

        void Check(string type, string item, XName id, XName reference, XName value) {
            HashSet<string> Defined(OfficeMergeVersion version) => version.Single(version.MainPart, type) is { } part && version.Root(part) is { } root
                ? new HashSet<string>(root.Elements(W + item).Select(element => (string?)element.Attribute(id) ?? string.Empty), StringComparer.Ordinal) : new HashSet<string>(StringComparer.Ordinal);
            HashSet<string> defined = Defined(merge.Local), before = Defined(merge.Incoming);
            before.UnionWith(Defined(merge.Ancestor));
            foreach (XElement element in document.Descendants(reference)) {
                if ((string?)element.Attribute(value) is not { } used || defined.Contains(used) || !before.Contains(used)) continue;
                merge.Conflict(Describe(merge.Local, merge.Local.MainPart, element) + " (" + item + ")", OfficeMergeConflictKind.DeletedAndChanged);
                return;
            }
        }
    }

    private static bool IsNewDuplicate(OfficePackageMerge merge, string number) =>
        merge.Ancestor.Root(merge.Ancestor.MainPart)!.Descendants().Count(element => element.Name.LocalName == "docPr" && (string?)element.Attribute("id") == number) < 2;

    internal override string Describe(OfficeMergeVersion version, string part, XElement element) {
        XElement? item = element.AncestorsAndSelf().FirstOrDefault(static ancestor => ancestor.Name.LocalName is "style" or "footnote" or "endnote" or "comment" or "num" or "abstractNum");
        if (item != null) {
            string? name = item.Name.LocalName == "style" ? (string?)item.Element(W + "name")?.Attribute(W + "val") : IdentityOf(item);
            return item.Name.LocalName + " " + (item.Name.LocalName == "style" ? "\"" + name + "\"" : name);
        }
        XElement? cell = element.AncestorsAndSelf(W + "tc").FirstOrDefault(), paragraph = element.AncestorsAndSelf(W + "p").LastOrDefault();
        XElement? table = element.AncestorsAndSelf(W + "tbl").FirstOrDefault();
        if (table != null) {
            string place = "table " + Number(table, W + "tbl");
            XElement? row = element.AncestorsAndSelf(W + "tr").FirstOrDefault();
            if (row != null) place += ", row " + (row.ElementsBeforeSelf(W + "tr").Count() + 1).ToString(CultureInfo.InvariantCulture);
            return cell == null ? place : place + ", cell " + (cell.ElementsBeforeSelf(W + "tc").Count() + 1).ToString(CultureInfo.InvariantCulture);
        }
        if (paragraph != null) return "paragraph " + Number(paragraph, W + "p");
        return element.Name.LocalName switch {
            "sectPr" => "section settings",
            "document" or "body" => "document",
            "sdt" => "content control " + Number(element, W + "sdt"),
            _ => part == version.MainPart ? element.Name.LocalName : Path.GetFileNameWithoutExtension(part) + (element.Parent == null ? string.Empty : " (" + element.Name.LocalName + ")")
        };

        static string Number(XElement item, XName name) => (item.Document!.Descendants(name).TakeWhile(other => other != item)
            .Count(other => name != W + "p" || !other.Ancestors(W + "tbl").Any() && !other.Ancestors(W + "p").Any()) + 1).ToString(CultureInfo.InvariantCulture);
    }

    internal override string? TextOf(OfficeMergeVersion version, XElement element) {
        string text = string.Join("\n", element.DescendantsAndSelf(W + "p").Select(static paragraph => string.Concat(paragraph.Descendants(W + "t").Select(static run => run.Value))));
        return text.Length == 0 ? null : text;
    }
}
