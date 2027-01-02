using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint.OpenXml;

/// <summary>How slides, layouts and shapes correspond between versions of a presentation.</summary>
internal sealed class PowerPointMergeFormat : OfficePackageMergeFormat {
    internal static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    internal static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    private static readonly HashSet<string> Containers = new(StringComparer.Ordinal) {
        "presentation", "sldIdLst", "sldMasterIdLst", "sldMaster", "sldLayoutIdLst", "sldLayout", "sld", "notes", "notesMaster", "handoutMaster",
        "cSld", "spTree", "grpSp", "sp", "pic", "graphicFrame", "cxnSp", "extLst", "cmLst", "cmAuthorLst", "authorLst", "tblStyleLst",
        "sectionLst", "section", "presentationPr"
    };
    /// <summary>The elements that list things of their own, where two new ones are two things.</summary>
    private static readonly HashSet<string> Lists = new(StringComparer.Ordinal) {
        "sldIdLst", "sldMasterIdLst", "sldLayoutIdLst", "spTree", "grpSp", "extLst", "cmLst", "cmAuthorLst", "authorLst", "tblStyleLst", "sectionLst", "section"
    };
    private static readonly string[] PresentationOrder = {
        "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst", "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst", "photoAlbum", "custDataLst", "kinsoku",
        "defaultTextStyle", "modifyVerifier", "extLst"
    };
    private static readonly string[] SlideOrder = {
        "cSld", "clrMap", "clrMapOvr", "sldLayoutIdLst", "transition", "timing", "hf", "txStyles", "notesStyle", "extLst"
    };
    private static readonly string[] ContentOrder = { "bg", "spTree", "custDataLst", "controls", "extLst" };
    private static readonly string[] ShapeOrder = {
        "nvSpPr", "nvPicPr", "nvCxnSpPr", "nvGraphicFramePr", "blipFill", "xfrm", "spPr", "style", "txBody", "graphic", "extLst"
    };
    private static readonly string[] ShowOrder = { "htmlPubPr", "webPr", "prnPr", "showPr", "clrMru", "extLst" };
    private static readonly HashSet<string> Shapes = new(StringComparer.Ordinal) { "sp", "grpSp", "pic", "graphicFrame", "cxnSp", "contentPart" };
    private static readonly HashSet<string> IgnoredExtensions = new(StringComparer.OrdinalIgnoreCase) {
        "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}", // creation id of a shape
        "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}", // creation id of a slide
        "{D42A27DB-BD31-4B8C-83A1-F6EECF244321}"  // modification id
    };

    private sealed class Identity {
        internal Identity(string value) => Value = value;
        internal string Value { get; }
    }

    internal override bool IsContainer(XElement element) => Containers.Contains(element.Name.LocalName)
        || element.Name.LocalName == "ext" && element.Elements().All(static child => child.Name.LocalName == "sectionLst")
        || element.Name == P14 + "sldIdLst";

    internal override string? IdentityOf(XElement element) {
        switch (element.Name.LocalName) {
            case "sldId" or "sldMasterId" or "sldLayoutId" or "section" or "cmAuthor" or "author":
                return (string?)element.Attribute("id");
            case "cm":
                return (string?)element.Attribute("id") ?? (string?)element.Attribute("authorId") + "/" + (string?)element.Attribute("idx");
            case "tblStyle":
                return (string?)element.Attribute("styleId");
            case "ext":
                return (string?)element.Attribute("uri");
            default:
                return IsShape(element) ? element.Annotation<Identity>()?.Value : null;
        }
    }

    internal override long? OrderOf(XElement parent, XElement child) {
        string[]? order = parent.Name.LocalName switch {
            "presentation" => PresentationOrder,
            "sld" or "sldLayout" or "sldMaster" or "notes" or "notesMaster" or "handoutMaster" when parent.Parent == null => SlideOrder,
            "cSld" => ContentOrder,
            "sp" or "pic" or "graphicFrame" or "cxnSp" => ShapeOrder,
            "presentationPr" => ShowOrder,
            _ => null
        };
        if (order == null) return null;
        // A newer transition stands in alternate content with an older one beside it.
        string name = child.Name.LocalName == "AlternateContent" ? child.Elements().Elements().FirstOrDefault()?.Name.LocalName ?? string.Empty : child.Name.LocalName;
        return Array.IndexOf(order, name) is var place && place >= 0 ? place : null;
    }

    // Shapes are drawn in their order, and either order of two new ones shows both.
    internal override bool KeepsBothAdditions(XElement parent) => Lists.Contains(parent.Name.LocalName);

    /// <summary>A group both versions added and then changed differently has no common state to compare with.</summary>
    internal override bool? MergeFacets(OfficePackageMerge merge, (string Ancestor, string Local, string Incoming) parts, XElement? ancestor, XElement local, XElement incoming, Func<XElement> import) =>
        ancestor == null && IsShape(local) ? false : null;

    internal override bool IsIgnored(XElement element) =>
        element.Name.LocalName == "ext" && (string?)element.Attribute("uri") is { } uri && IgnoredExtensions.Contains(uri)
        || element.Name.LocalName == "extLst" && element.Elements().All(IsIgnored) || element.Name.LocalName == "clrMru";

    internal override bool IsIgnored(XAttribute attribute) => attribute.Name.LocalName is "dirty" or "err" or "smtClean" or "lastIdx" && attribute.Name.Namespace == XNamespace.None;

    internal override bool IsIgnoredRelationship(string type) => type is "viewProps" or "printerSettings" or "changesInfo" or "revisionInfo" or "thumbnail";

    internal static bool IsShape(XElement element) => element.Name.Namespace == P && Shapes.Contains(element.Name.LocalName);

    internal static XElement? Drawing(XElement shape) => shape.Elements().FirstOrDefault(static child => child.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?
        .Elements().FirstOrDefault(static child => child.Name.LocalName == "cNvPr");

    internal static IEnumerable<XElement> ShapesOf(XElement root) => root.Element(P + "cSld")?.Element(P + "spTree")?.Descendants().Where(IsShape) ?? Enumerable.Empty<XElement>();

    private static string? CreationId(XElement drawing) => (string?)drawing.Element(A + "extLst")?.Elements(A + "ext").Elements()
        .FirstOrDefault(static element => element.Name.LocalName == "creationId")?.Attribute("id");

    // ---- Correspondence --------------------------------------------------------------------------------------------

    internal override void Prepare(OfficePackageMerge merge) {
        (string a, string l, string i) = (merge.Ancestor.MainPart, merge.Local.MainPart, merge.Incoming.MainPart);
        XElement ancestor = merge.Ancestor.Root(a)!, local = merge.Local.Root(l)!, incoming = merge.Incoming.Root(i)!;
        SeparateNewIds(ancestor, local, incoming, "sldId", static root => root.Element(P + "sldIdLst")?.Elements(P + "sldId"), id => SameSlide(merge, id));
        SeparateNewIds(ancestor, local, incoming, "sldMasterId", static root => root.Element(P + "sldMasterIdLst")?.Elements(P + "sldMasterId"), static _ => false);

        foreach (string type in new[] { "theme", "tableStyles", "commentAuthors", "authors", "presProps" }) merge.AlignSingle(type, type, a, l, i, bothNew: type != "theme");
        foreach (string type in new[] { "notesMaster", "handoutMaster" }) {
            (string? masterA, string? masterL, string? masterI) = merge.AlignSingle(type, type, a, l, i);
            // A presentation has one, which PowerPoint makes with the first notes.
            if (masterA == null && masterL != null && masterI != null) merge.KeepLocal(type, masterL, masterI);
            AlignShapes(merge, masterA, masterL, masterI);
            merge.AlignSingle(type + " theme", "theme", masterA, masterL, masterI);
        }
        foreach ((string id, string? masterA, string? masterL, string? masterI) in Listed(merge, a, l, i, "sldMasterIdLst", "sldMasterId")) {
            merge.Align("master " + id, masterA, masterL, masterI);
            AlignShapes(merge, masterA, masterL, masterI);
            merge.AlignSingle("master theme " + id, "theme", masterA, masterL, masterI);
            foreach ((string layout, string? layoutA, string? layoutL, string? layoutI) in Listed(merge, masterA, masterL, masterI, "sldLayoutIdLst", "sldLayoutId")) {
                merge.Align("layout " + layout, layoutA, layoutL, layoutI);
                AlignShapes(merge, layoutA, layoutL, layoutI);
            }
        }
        foreach ((string id, string? slideA, string? slideL, string? slideI) in Listed(merge, a, l, i, "sldIdLst", "sldId")) {
            merge.Align("slide " + id, slideA, slideL, slideI);
            AlignShapes(merge, slideA, slideL, slideI);
            (string? notesA, string? notesL, string? notesI) = merge.AlignSingle("notes " + id, "notesSlide", slideA, slideL, slideI);
            AlignShapes(merge, notesA, notesL, notesI);
            merge.AlignSingle("comments " + id, "comments", slideA, slideL, slideI, bothNew: true);
        }
    }

    /// <summary>Whether both versions hold the same new slide under the number, such as one both already took over.</summary>
    private static bool SameSlide(OfficePackageMerge merge, string id) {
        XElement? Slide(OfficeMergeVersion version) => version.Root(version.MainPart)!.Elements(P + "sldIdLst").Elements(P + "sldId").FirstOrDefault(slide => (string?)slide.Attribute("id") == id) is { } entry
            && PartOf(version, version.MainPart, entry) is { } part ? version.Root(part) : null;
        return XNode.DeepEquals(Slide(merge.Local), Slide(merge.Incoming));
    }

    private static List<(string Id, string? A, string? L, string? I)> Listed(OfficePackageMerge merge, string? a, string? l, string? i, string list, string item) {
        var result = new List<(string, string?, string?, string?)>();
        if (a == null) return result;
        Dictionary<string, string> local = Targets(merge.Local, l), incoming = Targets(merge.Incoming, i);
        foreach (KeyValuePair<string, string> entry in Targets(merge.Ancestor, a)) {
            local.TryGetValue(entry.Key, out string? mine);
            incoming.TryGetValue(entry.Key, out string? theirs);
            if (mine != null || theirs != null) result.Add((entry.Key, entry.Value, mine, theirs));
        }
        return result;

        Dictionary<string, string> Targets(OfficeMergeVersion version, string? part) {
            var targets = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XElement element in part == null ? Enumerable.Empty<XElement>() : version.Root(part)!.Elements(P + list).Elements(P + item)) {
                if (PartOf(version, part!, element) is { } target) targets[(string?)element.Attribute("id") ?? "#" + targets.Count.ToString(CultureInfo.InvariantCulture)] = target;
            }
            return targets;
        }
    }

    internal static string? PartOf(OfficeMergeVersion version, string part, XElement element) =>
        (string?)element.Attribute(R + "id") is { } id && version.Relationships(part).TryGetValue(id, out OfficeOpcRelationship? relationship) ? version.Target(relationship, part) : null;

    /// <summary>Two people who each add a slide both take the next free number.</summary>
    private static void SeparateNewIds(XElement ancestor, XElement local, XElement incoming, string item, Func<XElement, IEnumerable<XElement>?> items, Func<string, bool> same) {
        HashSet<string> Ids(XElement root) => new((items(root) ?? Enumerable.Empty<XElement>()).Select(static element => (string?)element.Attribute("id") ?? string.Empty), StringComparer.Ordinal);
        HashSet<string> known = Ids(ancestor), mine = Ids(local), theirs = Ids(incoming);
        foreach (string id in theirs.Where(id => !known.Contains(id) && mine.Contains(id) && !same(id)).ToList()) {
            uint next = 256;
            foreach (string used in known.Concat(mine).Concat(theirs)) if (uint.TryParse(used, NumberStyles.None, CultureInfo.InvariantCulture, out uint value) && value >= next) next = value + 1;
            string free = next.ToString(CultureInfo.InvariantCulture);
            theirs.Add(free);
            foreach (XElement element in incoming.Descendants()) {
                if (element.Name.LocalName == item && (string?)element.Attribute("id") == id) element.SetAttributeValue("id", free);
            }
        }
    }

    private static void AlignShapes(OfficePackageMerge merge, string? a, string? l, string? i) {
        if (a == null || merge.Ancestor.Root(a) is not { } ancestor) return;
        var byCreation = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var byNumber = new Dictionary<string, (XName Name, string? Creation)>(StringComparer.Ordinal);
        foreach (XElement shape in ShapesOf(ancestor)) {
            if (Drawing(shape) is not { } drawing || (string?)drawing.Attribute("id") is not { } number || byNumber.ContainsKey(number)) continue;
            string? creation = CreationId(drawing);
            byNumber.Add(number, (shape.Name, creation));
            if (creation != null && !byCreation.ContainsKey(creation)) byCreation.Add(creation, number);
            shape.AddAnnotation(new Identity(number));
        }
        XElement? local = l == null ? null : merge.Local.Root(l), incoming = i == null ? null : merge.Incoming.Root(i);
        if (local != null) Identify(local, "local ");
        if (incoming == null) return;
        List<XElement> added = Identify(incoming, "incoming ");
        if (local == null) return;
        // A new shape takes a number that neither version uses, in animations and connectors too.
        var used = new HashSet<string>(byNumber.Keys.Concat(Numbers(local)).Concat(Numbers(incoming)), StringComparer.Ordinal);
        var mine = new HashSet<string>(byNumber.Keys.Concat(Numbers(local)), StringComparer.Ordinal);
        int next = 2;
        foreach (XElement shape in added) {
            XElement drawing = Drawing(shape)!;
            string number = (string)drawing.Attribute("id")!;
            if (!mine.Contains(number) || shape.Annotation<Identity>()!.Value is { } identity && !identity.StartsWith("incoming ", StringComparison.Ordinal)
                && ShapesOf(local).Any(other => other.Annotation<Identity>()?.Value == identity)) continue;
            while (!used.Add(next.ToString(CultureInfo.InvariantCulture))) next++;
            string free = next.ToString(CultureInfo.InvariantCulture);
            drawing.SetAttributeValue("id", free);
            foreach (XElement element in incoming.Descendants()) {
                if ((string?)element.Attribute("spid") == number) element.SetAttributeValue("spid", free);
                if (element.Name.LocalName is "stCxn" or "endCxn" && (string?)element.Attribute("id") == number) element.SetAttributeValue("id", free);
            }
        }

        List<XElement> Identify(XElement root, string prefix) {
            var fresh = new List<XElement>();
            var claimed = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement shape in ShapesOf(root)) {
                if (Drawing(shape) is not { } drawing || (string?)drawing.Attribute("id") is not { } number) continue;
                string? creation = CreationId(drawing);
                if (creation != null && byCreation.TryGetValue(creation, out string? known) && claimed.Add(known)) shape.AddAnnotation(new Identity(known));
                else if (byNumber.TryGetValue(number, out (XName Name, string? Creation) entry) && entry.Name == shape.Name
                    && (entry.Creation == null || creation == null) && claimed.Add(number)) shape.AddAnnotation(new Identity(number));
                else if (creation == null && local != null && root == incoming && ShapesOf(local).FirstOrDefault(other => other.Annotation<Identity>()?.Value == "local " + number) is { } same
                    && XNode.DeepEquals(same, shape)) {
                    // The same edit in both versions, such as one both already took over, stays one shape.
                    shape.AddAnnotation(new Identity("local " + number));
                } else {
                    shape.AddAnnotation(new Identity(creation ?? prefix + number));
                    fresh.Add(shape);
                }
            }
            return fresh;
        }

        static IEnumerable<string> Numbers(XElement root) => root.Descendants().Where(static element => element.Name.LocalName == "cNvPr").Select(static element => (string?)element.Attribute("id") ?? string.Empty);
    }

    internal override void Finish(OfficePackageMerge merge) {
        XElement root = merge.Local.Root(merge.Local.MainPart)!;
        SeparateLayoutIds(merge, root);
        // A custom show can't list a slide that is gone.
        var slides = new HashSet<string?>(root.Elements(P + "sldIdLst").Elements(P + "sldId").Select(static slide => (string?)slide.Attribute(R + "id")));
        foreach (XElement entry in root.Elements(P + "custShowLst").Descendants(P + "sld").ToList()) {
            if (slides.Contains((string?)entry.Attribute(R + "id"))) continue;
            entry.Remove();
            merge.MarkChanged(merge.Local.MainPart);
        }
        var listed = new HashSet<string?>(root.Elements(P + "sldIdLst").Elements(P + "sldId").Select(static slide => (string?)slide.Attribute("id")));
        foreach (XElement entry in root.Descendants(P14 + "sldId").ToList()) {
            if (listed.Contains((string?)entry.Attribute("id"))) continue;
            entry.Remove();
            merge.MarkChanged(merge.Local.MainPart);
        }
    }

    /// <summary>Masters and layouts share their numbers, and two people who each add a design both take the next free ones.</summary>
    private static void SeparateLayoutIds(OfficePackageMerge merge, XElement root) {
        List<XElement> masters = root.Elements(P + "sldMasterIdLst").Elements(P + "sldMasterId").ToList();
        var items = masters.Select(master => (Part: merge.Local.MainPart, Element: master)).ToList();
        foreach (XElement master in masters) {
            if (PartOf(merge.Local, merge.Local.MainPart, master) is not { } part || merge.Local.Root(part) is not { } content) continue;
            items.AddRange(content.Elements(P + "sldLayoutIdLst").Elements(P + "sldLayoutId").Select(layout => (part, layout)));
        }
        var used = new HashSet<uint>();
        uint next = Math.Max(2147483648, items.Select(static item => (uint?)item.Element.Attribute("id") ?? 0).DefaultIfEmpty().Max());
        foreach ((string part, XElement element) in items) {
            if ((uint?)element.Attribute("id") is not { } id || used.Add(id)) continue;
            element.SetAttributeValue("id", ++next);
            used.Add(next);
            merge.MarkChanged(part);
        }
    }

    // ---- Naming ----------------------------------------------------------------------------------------------------

    internal override string Describe(OfficeMergeVersion version, string part, XElement element) {
        XElement? shape = element.AncestorsAndSelf().FirstOrDefault(IsShape);
        string place = PlaceOf(version, part, element);
        return shape == null ? place : place + ", shape \"" + NameOf(shape) + "\"";
    }

    private static string PlaceOf(OfficeMergeVersion version, string part, XElement element) {
        int number = 0;
        foreach (XElement slide in version.Root(version.MainPart)!.Elements(P + "sldIdLst").Elements(P + "sldId")) {
            number++;
            if (slide == element || PartOf(version, version.MainPart, slide) is not { } name) {
                if (slide == element) return "slide " + number.ToString(CultureInfo.InvariantCulture);
                continue;
            }
            if (string.Equals(name, part, StringComparison.OrdinalIgnoreCase)) return "slide " + number.ToString(CultureInfo.InvariantCulture);
            if (version.Single(name, "notesSlide") is { } notes && string.Equals(notes, part, StringComparison.OrdinalIgnoreCase)) return "notes of slide " + number.ToString(CultureInfo.InvariantCulture);
            if (version.Single(name, "comments") is { } comments && string.Equals(comments, part, StringComparison.OrdinalIgnoreCase)) return "comments on slide " + number.ToString(CultureInfo.InvariantCulture);
        }
        string? title = (string?)version.Root(part)?.Element(P + "cSld")?.Attribute("name");
        return version.Root(part)?.Name.LocalName switch {
            "presentation" => "presentation",
            "sldLayout" => "layout \"" + title + "\"",
            "sldMaster" => "slide master",
            "presentationPr" => "slide show settings",
            _ => part
        };
    }

    internal static string NameOf(XElement shape) => (string?)Drawing(shape)?.Attribute("name") ?? string.Empty;

    internal override string? TextOf(OfficeMergeVersion version, XElement element) => Text(element);

    internal static string? Text(XElement element) {
        string text = string.Join("\n", element.DescendantsAndSelf(A + "p").Select(static paragraph => string.Concat(paragraph.Descendants()
            .Where(static run => run.Name == A + "t" || run.Name == A + "br").Select(static run => run.Name == A + "br" ? "\v" : run.Value))));
        return text.Length == 0 ? null : text;
    }
}
