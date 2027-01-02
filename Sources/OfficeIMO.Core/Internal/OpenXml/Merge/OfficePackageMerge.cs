using System.Threading;
using System.Xml.Linq;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// Combines two sets of changes to the same package. The result is the local version with the incoming changes added; a
/// place both changed, or a change that can't be placed safely, is a conflict and no result is made.
/// </summary>
internal sealed class OfficePackageMerge : IDisposable {
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private readonly OfficePackageMergeFormat _format;
    private readonly CancellationToken _cancellationToken;
    private readonly List<OfficeMergeConflict> _conflicts = new();
    private readonly List<(string? Ancestor, string? Local, string? Incoming)> _aligned = new();
    private readonly Dictionary<string, string?> _localCounterparts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _importedParts = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _changed = new(StringComparer.OrdinalIgnoreCase);

    private OfficePackageMerge(OfficePackageMergeFormat format, byte[] ancestor, byte[] local, byte[] incoming, CancellationToken cancellationToken) {
        _format = format;
        _cancellationToken = cancellationToken;
        Ancestor = new OfficeMergeVersion(format, ancestor);
        Local = new OfficeMergeVersion(format, local);
        Incoming = new OfficeMergeVersion(format, incoming);
    }

    internal OfficeMergeVersion Ancestor { get; }
    internal OfficeMergeVersion Local { get; }
    internal OfficeMergeVersion Incoming { get; }

    public void Dispose() {
        Ancestor.Dispose();
        Local.Dispose();
        Incoming.Dispose();
    }

    /// <summary>The merged package.</summary>
    /// <exception cref="OfficeMergeConflictException">The changes overlap.</exception>
    internal static byte[] Run(OfficePackageMergeFormat format, byte[] ancestor, byte[] local, byte[] incoming, CancellationToken cancellationToken) {
        using OfficePackageMerge merge = Open(format, ancestor, local, incoming, cancellationToken);
        return merge.Run();
    }

    /// <summary>Opens the versions and pairs what belongs together, without merging anything.</summary>
    internal static OfficePackageMerge Open(OfficePackageMergeFormat format, byte[] ancestor, byte[] local, byte[] incoming, CancellationToken cancellationToken) {
        var merge = new OfficePackageMerge(format, ancestor, local, incoming, cancellationToken);
        try {
            merge.Align("main", merge.Ancestor.MainPart, merge.Local.MainPart, merge.Incoming.MainPart);
            format.Prepare(merge);
            return merge;
        } catch {
            merge.Dispose();
            throw;
        }
    }

    private byte[] Run() {
        if (Local.Package.PartNames.Any(static name => name.StartsWith("/_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
            throw new NotSupportedException("A signed document can't take changes from another version. Remove its signatures first.");
        var mentioned = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
        foreach ((_, string? local, _) in _aligned) if (local != null) mentioned[local] = Mentioned(local);
        // Fingerprints describe the versions as they were, so all of them are taken before the first change.
        foreach ((_, string? local, _) in _aligned) {
            if (local != null && Local.Root(local) is { } root) Local.Hash(local, root);
        }
        HashSet<string> reached = Reachable();
        for (int index = 0; index < _aligned.Count; index++) MergePart(_aligned[index].Ancestor, _aligned[index].Local, _aligned[index].Incoming);
        foreach (string type in new[] { OfficeOpcRelationshipTypes.CoreProperties, OfficeOpcRelationshipTypes.CustomProperties, OfficeOpcRelationshipTypes.ExtendedProperties }) MergeProperties(type);
        if (_conflicts.Count == 0) _format.Finish(this);
        ThrowConflicts();

        foreach (string part in _changed) Local.Save(part);
        RemoveAbandonedParts(mentioned, reached);
        _format.Verify(this, Reachable());
        ThrowConflicts();
        using var output = new MemoryStream();
        Local.Package.Save(output);
        return output.ToArray();
    }

    private void ThrowConflicts() {
        if (_conflicts.Count > 0) throw new OfficeMergeConflictException(_conflicts.AsReadOnly());
    }

    // ---- What formats use ------------------------------------------------------------------------------------------

    /// <summary>Declares that the parts are the same piece of the document in every version that still has it.</summary>
    internal void Align(string identity, string? ancestor, string? local, string? incoming) {
        if (ancestor != null && Ancestor.IsAligned(ancestor)) return;
        if (ancestor != null) Ancestor.Align(ancestor, identity);
        if (local != null) Local.Align(local, identity);
        if (incoming != null) {
            Incoming.Align(incoming, identity);
            _localCounterparts[incoming] = local;
        }
        _aligned.Add((ancestor, local, incoming));
    }

    /// <summary>Uses the local part wherever the incoming version refers to its own, when both added one that programs make on their own.</summary>
    internal void KeepLocal(string identity, string local, string incoming) {
        Local.Align(local, identity);
        Incoming.Align(incoming, identity);
        _localCounterparts[incoming] = local;
    }

    /// <summary>
    /// Aligns the part each version relates to once by the type, when the ancestor and another version have it. With
    /// <paramref name="bothNew"/>, also the parts both versions added, such as their first comments.
    /// </summary>
    internal (string? Ancestor, string? Local, string? Incoming) AlignSingle(string identity, string type, string? ancestor, string? local, string? incoming, bool bothNew = false) {
        string? a = ancestor == null ? null : Ancestor.Single(ancestor, type);
        string? l = local == null ? null : Local.Single(local, type);
        string? i = incoming == null ? null : Incoming.Single(incoming, type);
        if (a != null ? l != null || i != null : bothNew && l != null && i != null) Align(identity, a, l, i);
        return (a, l, i);
    }

    internal void Conflict(string location, OfficeMergeConflictKind kind, string? ancestor = null, string? local = null, string? incoming = null) =>
        _conflicts.Add(new OfficeMergeConflict(location, kind, ancestor, local, incoming));

    internal void MarkChanged(string localPart) => _changed.Add(localPart);

    internal bool IsChanged(string localPart) => _changed.Contains(localPart);

    /// <summary>Whether the markup of a part of the result still uses the relationship.</summary>
    internal bool IsInUse(string localPart, string relationshipId) => Mentioned(localPart).Contains(relationshipId);

    /// <summary>Removes a part of the main part that can be made again.</summary>
    internal void RemovePart(string localPart) {
        foreach (OfficeOpcRelationship relationship in Local.Relationships(Local.MainPart).Values.ToList()) {
            if (string.Equals(Local.Target(relationship, Local.MainPart), localPart, StringComparison.OrdinalIgnoreCase)) RemoveRelationship(Local.MainPart, relationship.Id);
        }
        Local.Package.DeletePart(localPart);
    }

    // ---- Parts -----------------------------------------------------------------------------------------------------

    private void MergePart(string? a, string? l, string? i) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (a == null) {
            if (Local.Root(l!) is { } mine && Incoming.Root(i!) is { } theirs) MergeElement(new Scope(string.Empty, l!, i!), null, mine, theirs);
            return;
        }
        if (l == null || i == null) {
            OfficeMergeVersion kept = l == null ? Incoming : Local;
            string? part = l ?? i;
            if (part != null && Content(Ancestor, a) != Content(kept, part)) {
                XElement? root = Ancestor.Root(a);
                Conflict(root == null ? a : _format.Describe(Ancestor, a, root), OfficeMergeConflictKind.DeletedAndChanged,
                    TextOf(Ancestor, a), l == null ? null : TextOf(Local, l), i == null ? null : TextOf(Incoming, i));
            }
            return;
        }

        XElement? ancestorRoot = Ancestor.Root(a), localRoot = Local.Root(l), incomingRoot = Incoming.Root(i);
        if (ancestorRoot == null || localRoot == null || incomingRoot == null) {
            OfficeMergeHash before = Content(Ancestor, a), mine = Content(Local, l), theirs = Content(Incoming, i);
            if (theirs == before || theirs == mine) return;
            if (mine != before) Conflict(l, OfficeMergeConflictKind.BothChanged);
            else {
                byte[] content = Incoming.Package.ReadPartBytes(i);
                Local.Package.ReplacePart(l, content, content.Length);
            }
            return;
        }
        MergeElement(new Scope(a, l, i), ancestorRoot, localRoot, incomingRoot);
        MergeImplicitRelationships(a, l, i);
    }

    private static OfficeMergeHash Content(OfficeMergeVersion version, string part) {
        if (version.Root(part) is { } root) {
            OfficeMergeHash hash = version.Hash(part, root);
            foreach (string token in version.ImplicitRelationships(part).Select(relationship => version.Token(part, relationship)).OrderBy(static token => token, StringComparer.Ordinal)) hash = hash.Add(token);
            return hash;
        }
        return OfficeMergeHash.Start.Add(Convert.ToBase64String(version.Package.ReadPartBytes(part)));
    }

    private string? TextOf(OfficeMergeVersion version, string part) => version.Root(part) is { } root ? _format.TextOf(version, root) : null;

    private void MergeImplicitRelationships(string a, string l, string i) {
        ILookup<string, OfficeOpcRelationship> ancestor = ByType(Ancestor, a), local = ByType(Local, l), incoming = ByType(Incoming, i);
        foreach (string type in ancestor.Concat(incoming).Select(static group => group.Key).Distinct().ToList()) {
            string before = Tokens(Ancestor, a, ancestor[type]), mine = Tokens(Local, l, local[type]), theirs = Tokens(Incoming, i, incoming[type]);
            if (theirs == before || theirs == mine) continue;
            if (mine != before) {
                Conflict(_format.Describe(Local, l, Local.Root(l)!) + " (" + type + ")", OfficeMergeConflictKind.BothChanged);
                continue;
            }
            var wanted = new HashSet<string>(incoming[type].Select(relationship => Incoming.Token(i, relationship)), StringComparer.Ordinal);
            foreach (OfficeOpcRelationship relationship in local[type].ToList()) {
                if (!wanted.Remove(Local.Token(l, relationship))) RemoveRelationship(l, relationship.Id);
            }
            foreach (OfficeOpcRelationship relationship in incoming[type].ToList()) {
                if (wanted.Remove(Incoming.Token(i, relationship))) ImportRelationship(i, relationship, l, null);
            }
        }

        static ILookup<string, OfficeOpcRelationship> ByType(OfficeMergeVersion version, string part) =>
            version.ImplicitRelationships(part).ToLookup(static relationship => OfficeMergeVersion.TypeOf(relationship), StringComparer.Ordinal);
        static string Tokens(OfficeMergeVersion version, string part, IEnumerable<OfficeOpcRelationship> relationships) =>
            string.Join("\n", relationships.Select(relationship => version.Token(part, relationship)).OrderBy(static token => token, StringComparer.Ordinal));
    }

    private static readonly HashSet<string> OwnProperties = new(StringComparer.Ordinal) { "modified", "created", "lastModifiedBy", "revision", "lastPrinted", "version" };
    private static readonly HashSet<string> WrittenProperties = new(StringComparer.Ordinal) { "Manager", "Company", "HyperlinkBase" };

    /// <summary>Title, author, custom properties and the like, one by one. Those that programs write on their own stay local.</summary>
    private void MergeProperties(string type) {
        string? a = Ancestor.Package.GetRelatedPartName(null, type), l = Local.Package.GetRelatedPartName(null, type), i = Incoming.Package.GetRelatedPartName(null, type);
        if (i == null && a == null) return;
        if (l == null) {
            if (i == null || a != null) return;
            string imported = ImportPart(i)!;
            Local.Package.AddRelationship(null, type, imported.TrimStart('/'));
            return;
        }
        Dictionary<string, XElement> before = Read(Ancestor, a), mine = Read(Local, l), theirs = Read(Incoming, i);
        foreach (string name in theirs.Keys.Concat(before.Keys).Distinct().ToList()) {
            before.TryGetValue(name, out XElement? old);
            mine.TryGetValue(name, out XElement? own);
            theirs.TryGetValue(name, out XElement? other);
            if (Value(other) == Value(old) || Value(other) == Value(own)) continue;
            if (Value(own) != Value(old)) {
                Conflict("property \"" + name + "\"", OfficeMergeConflictKind.BothChanged, Value(old), Value(own), Value(other));
                continue;
            }
            XElement root = Local.Root(l)!;
            if (other == null) own!.Remove();
            else {
                var copy = new XElement(other);
                if (type == OfficeOpcRelationshipTypes.CustomProperties)
                    copy.SetAttributeValue("pid", (string?)own?.Attribute("pid") ?? (root.Elements().Select(static item => (int?)item.Attribute("pid") ?? 1).DefaultIfEmpty(1).Max() + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
                if (own == null) root.Add(copy);
                else own.ReplaceWith(copy);
            }
            _changed.Add(l);
        }

        Dictionary<string, XElement> Read(OfficeMergeVersion version, string? part) {
            var items = new Dictionary<string, XElement>(StringComparer.Ordinal);
            if (part == null || version.Root(part) is not { } root) return items;
            foreach (XElement item in root.Elements()) {
                string name = type == OfficeOpcRelationshipTypes.CustomProperties ? (string?)item.Attribute("name") ?? string.Empty : item.Name.LocalName;
                if (type == OfficeOpcRelationshipTypes.ExtendedProperties ? WrittenProperties.Contains(name) : type == OfficeOpcRelationshipTypes.CustomProperties || !OwnProperties.Contains(name)) items[name] = item;
            }
            return items;
        }

        static string? Value(XElement? item) => string.IsNullOrEmpty(item?.Value) ? null : item!.Value;
    }

    // ---- Elements --------------------------------------------------------------------------------------------------

    private readonly record struct Scope(string Ancestor, string Local, string Incoming);

    /// <summary>Returns the element of the result, which is another node when the incoming one was taken whole.</summary>
    private XElement MergeElement(Scope scope, XElement? a, XElement l, XElement i) {
        OfficeMergeHash? before = a == null ? null : Ancestor.Hash(scope.Ancestor, a);
        OfficeMergeHash mine = Local.Hash(scope.Local, l), theirs = Incoming.Hash(scope.Incoming, i);
        if (theirs == mine || theirs == before) return l;
        if (_format.MergeFacets(this, (scope.Ancestor, scope.Local, scope.Incoming), a, l, i, () => Import(scope, i)) is { } merged) {
            if (merged) _changed.Add(scope.Local);
            else Conflict(scope, OfficeMergeConflictKind.BothChanged, a, l, i);
            return l;
        }
        if (l.Name == i.Name && (a == null || a.Name == l.Name) && _format.IsContainer(l)) {
            MergeAttributes(scope, a, l, i);
            MergeChildren(scope, a, l, i);
        } else if (mine == before) {
            XElement copy = Import(scope, i);
            l.AddAfterSelf(copy);
            l.Remove();
            _changed.Add(scope.Local);
            return copy;
        } else {
            Conflict(scope, OfficeMergeConflictKind.BothChanged, a, l, i);
        }
        return l;
    }

    private void MergeAttributes(Scope scope, XElement? a, XElement l, XElement i) {
        XName[] names = i.Attributes().Concat(a?.Attributes() ?? Enumerable.Empty<XAttribute>()).Where(Incoming.IsMeaningful)
            .Select(static attribute => attribute.Name).Distinct().ToArray();
        foreach (XName name in names) {
            string? before = Value(Ancestor, scope.Ancestor, a?.Attribute(name)), mine = Value(Local, scope.Local, l.Attribute(name)),
                theirs = Value(Incoming, scope.Incoming, i.Attribute(name));
            if (theirs == before || theirs == mine) continue;
            if (mine != before) {
                Conflict(scope, OfficeMergeConflictKind.BothChanged, a, l, i);
                return;
            }
            var carrier = new XElement(i.Name, i.Attribute(name));
            if (theirs != null) ImportReferences(scope, i, carrier);
            l.SetAttributeValue(name, theirs == null ? null : carrier.Attribute(name)?.Value);
            _changed.Add(scope.Local);
        }

        static string? Value(OfficeMergeVersion version, string part, XAttribute? attribute) => attribute == null ? null : version.Value(part, attribute);
    }

    private void MergeChildren(Scope scope, XElement? a, XElement l, XElement i) {
        List<XElement> ancestor = Children(a), local = Children(l), incoming = Children(i);
        int[] toLocal = OfficeMergeMatching.Match(ancestor, local, _format.IdentityOf, element => Ancestor.Hash(scope.Ancestor, element), element => Local.Hash(scope.Local, element));
        int[] toIncoming = OfficeMergeMatching.Match(ancestor, incoming, _format.IdentityOf, element => Ancestor.Hash(scope.Ancestor, element), element => Incoming.Hash(scope.Incoming, element));

        // The node of the result that stands for each incoming element.
        var counterpart = new Dictionary<XElement, XElement>();
        var removed = new List<XElement>();
        for (int index = 0; index < ancestor.Count; index++) {
            XElement? mine = toLocal[index] < 0 ? null : local[toLocal[index]], theirs = toIncoming[index] < 0 ? null : incoming[toIncoming[index]];
            if (mine != null && theirs != null) counterpart[theirs] = mine;
            else if (mine != null) {
                if (Local.Hash(scope.Local, mine) == Ancestor.Hash(scope.Ancestor, ancestor[index])) removed.Add(mine);
                else Conflict(scope, OfficeMergeConflictKind.DeletedAndChanged, ancestor[index], mine, null);
            } else if (theirs != null && Incoming.Hash(scope.Incoming, theirs) != Ancestor.Hash(scope.Ancestor, ancestor[index])) {
                Conflict(scope, OfficeMergeConflictKind.DeletedAndChanged, ancestor[index], null, theirs);
            }
        }

        bool ordered = local.Concat(incoming).Any(child => _format.OrderOf(l, child) != null);
        if (!ordered && !MergeOrder(scope, l, ancestor, local, incoming, toLocal, toIncoming)) return;

        var localKnown = new HashSet<int>(toLocal.Where(static index => index >= 0));
        var localAdditions = new HashSet<XElement>(local.Where((_, index) => !localKnown.Contains(index)));
        var incomingKnown = new HashSet<int>(toIncoming.Where(static index => index >= 0));
        Dictionary<XElement, int> localGaps = Gaps(local, toLocal, toIncoming);
        Dictionary<XElement, int> incomingGaps = Gaps(incoming, toIncoming, toLocal);
        var identified = new Dictionary<string, XElement>(StringComparer.Ordinal);
        var unidentified = new List<XElement>();
        foreach (XElement addition in local.Where(localAdditions.Contains)) {
            if (_format.IdentityOf(addition) is not { } name) unidentified.Add(addition);
            else if (!identified.ContainsKey(name)) identified.Add(name, addition);
        }
        var additions = new List<XElement>();
        var shared = new HashSet<XElement>();
        for (int index = 0; index < incoming.Count; index++) {
            if (incomingKnown.Contains(index)) continue;
            XElement addition = incoming[index];
            string? identity = _format.IdentityOf(addition);
            OfficeMergeHash hash = Incoming.Hash(scope.Incoming, addition);
            XElement? same = null;
            if (identity != null && identified.TryGetValue(identity, out XElement? candidate) && candidate.Name == addition.Name) same = candidate;
            else if (identity == null) {
                same = unidentified.FirstOrDefault(other => !shared.Contains(other) && other.Name == addition.Name
                    && (localGaps[other] == incomingGaps[addition] && Local.Hash(scope.Local, other) == hash
                        || ordered && _format.OrderOf(l, other) is { } place && place == _format.OrderOf(l, addition) && local.Count(item => item.Name == other.Name) == 1));
            }
            if (same == null) {
                additions.Add(addition);
                continue;
            }
            shared.Add(same);
            counterpart[addition] = MergeElement(scope, null, same, addition);
        }

        if (ordered && !_format.KeepsBothAdditions(l)) {
            foreach (XElement addition in additions) {
                XElement? rival = local.FirstOrDefault(candidate => localAdditions.Contains(candidate) && !shared.Contains(candidate) && _format.OrderOf(l, candidate) == _format.OrderOf(l, addition));
                if (rival == null) continue;
                Conflict(scope, OfficeMergeConflictKind.BothChanged, null, rival, addition);
                return;
            }
        }
        if (!ordered && !_format.KeepsBothAdditions(l)) {
            foreach (XElement addition in additions) {
                XElement? rival = localAdditions.FirstOrDefault(candidate => !shared.Contains(candidate) && localGaps[candidate] == incomingGaps[addition]);
                if (rival == null) continue;
                Conflict(scope, OfficeMergeConflictKind.BothChanged, null, rival, addition);
                return;
            }
        }

        for (int index = 0; index < ancestor.Count; index++) {
            if (toLocal[index] < 0 || toIncoming[index] < 0) continue;
            XElement theirs = incoming[toIncoming[index]];
            counterpart[theirs] = MergeElement(scope, ancestor[index], local[toLocal[index]], theirs);
        }

        XElement? last = null;
        var toAdd = new HashSet<XElement>(additions);
        foreach (XElement element in incoming) {
            if (counterpart.TryGetValue(element, out XElement? node)) {
                if (node.Parent == l) last = node;
                continue;
            }
            if (!toAdd.Contains(element)) continue;
            XElement copy = Import(scope, element);
            XElement? place = last;
            // Local additions at the same place come first, also those behind something the incoming version removed.
            while ((place == null ? l.Elements().FirstOrDefault() : place.ElementsAfterSelf().FirstOrDefault()) is { } next && (localAdditions.Contains(next) || removed.Contains(next))) place = next;
            if (place == null) l.AddFirst(copy);
            else place.AddAfterSelf(copy);
            _changed.Add(scope.Local);
            last = copy;
        }
        if (removed.Count > 0) {
            // All at once, because removing one element looks for its predecessor from the start.
            var gone = new HashSet<XNode>(removed);
            List<XNode> kept = l.Nodes().Where(node => !gone.Contains(node)).ToList();
            l.RemoveNodes();
            l.Add(kept);
            _changed.Add(scope.Local);
        }
        if (ordered && additions.Count > 0) Sort(l);
    }

    private List<XElement> Children(XElement? parent) =>
        parent == null ? new List<XElement>() : parent.Elements().Where(child => !_format.IsIgnored(child)).ToList();

    /// <summary>For each element, the last ancestor element before it that both versions kept, or -1 at the start.</summary>
    private static Dictionary<XElement, int> Gaps(List<XElement> elements, int[] map, int[] other) {
        var known = new Dictionary<int, int>();
        for (int index = 0; index < map.Length; index++) if (map[index] >= 0 && other[index] >= 0) known[map[index]] = index;
        var gaps = new Dictionary<XElement, int>();
        int gap = -1;
        for (int index = 0; index < elements.Count; index++) {
            if (known.TryGetValue(index, out int ancestor)) gap = ancestor;
            gaps[elements[index]] = gap;
        }
        return gaps;
    }

    /// <summary>Takes over a new order of the incoming version. False when both versions moved things.</summary>
    private bool MergeOrder(Scope scope, XElement l, List<XElement> ancestor, List<XElement> local, List<XElement> incoming, int[] toLocal, int[] toIncoming) {
        int[] common = Enumerable.Range(0, ancestor.Count).Where(index => toLocal[index] >= 0 && toIncoming[index] >= 0).ToArray();
        int[] mine = common.OrderBy(index => toLocal[index]).ToArray(), theirs = common.OrderBy(index => toIncoming[index]).ToArray();
        if (theirs.SequenceEqual(common) || theirs.SequenceEqual(mine)) return true;
        if (!mine.SequenceEqual(common)) {
            Conflict(_format.Describe(Local, scope.Local, l) + " (order)", OfficeMergeConflictKind.BothChanged);
            return false;
        }
        // What stands after a moved element in the local version and has no place of its own moves with it.
        var groups = new Dictionary<int, List<XElement>>();
        var lead = new List<XElement>();
        List<XElement> current = lead;
        var starts = common.ToDictionary(index => local[toLocal[index]], static index => index);
        foreach (XElement element in l.Elements().ToList()) {
            if (starts.TryGetValue(element, out int start)) groups[start] = current = new List<XElement>();
            current.Add(element);
        }
        foreach (XElement element in l.Elements().ToList()) element.Remove();
        l.Add(lead);
        foreach (int index in theirs) l.Add(groups[index]);
        _changed.Add(scope.Local);
        return true;
    }

    private void Sort(XElement parent) {
        List<XElement> children = parent.Elements().ToList();
        long place = long.MinValue;
        var keyed = new List<(long Place, XElement Element)>();
        foreach (XElement child in children) {
            place = _format.OrderOf(parent, child) ?? place;
            keyed.Add((place, child));
        }
        List<XElement> sorted = keyed.OrderBy(static entry => entry.Place).Select(static entry => entry.Element).ToList();
        if (sorted.SequenceEqual(children)) return;
        foreach (XElement child in children) child.Remove();
        parent.Add(sorted);
    }

    private void Conflict(Scope scope, OfficeMergeConflictKind kind, XElement? a, XElement? l, XElement? i) {
        string location = l != null ? _format.Describe(Local, scope.Local, l) : a != null ? _format.Describe(Ancestor, scope.Ancestor, a)
            : _format.Describe(Incoming, scope.Incoming, i!);
        Conflict(location, kind, a == null ? null : _format.TextOf(Ancestor, a), l == null ? null : _format.TextOf(Local, l),
            i == null ? null : _format.TextOf(Incoming, i));
    }

    // ---- Copying from the incoming version --------------------------------------------------------------------------

    private XElement Import(Scope scope, XElement element) {
        var copy = new XElement(element);
        CarryNamespaces(scope, element, copy);
        ImportReferences(scope, element, copy);
        return copy;
    }

    private void ImportReferences(Scope scope, XElement source, XElement copy) {
        foreach (XElement element in copy.DescendantsAndSelf()) {
            foreach (XAttribute attribute in element.Attributes()) {
                if (!OfficeMergeVersion.IsRelationshipAttribute(attribute) || !Incoming.Relationships(scope.Incoming).TryGetValue(attribute.Value, out OfficeOpcRelationship? relationship)) continue;
                attribute.Value = ImportRelationship(scope.Incoming, relationship, scope.Local, null);
            }
        }
        _format.Import(this, scope.Incoming, copy);
    }

    private string ImportRelationship(string incomingPart, OfficeOpcRelationship relationship, string localPart, string? id) {
        if (id == null) {
            string type = OfficeMergeVersion.TypeOf(relationship), token = Incoming.Token(incomingPart, relationship);
            foreach (OfficeOpcRelationship candidate in Local.Relationships(localPart).Values) {
                if (OfficeMergeVersion.TypeOf(candidate) == type && Local.Token(localPart, candidate) == token) return candidate.Id;
            }
        }
        string target = relationship.Target;
        if (!relationship.IsExternal) {
            if (Incoming.Target(relationship, incomingPart) is not { } part || ImportPart(part) is not { } imported) return relationship.Id;
            target = OfficeOpcPartNames.GetRelativeTarget(localPart, imported);
        }
        string added = Local.Package.AddRelationship(localPart, relationship.Type, target, relationship.IsExternal, id);
        Local.ForgetRelationships(localPart);
        return added;
    }

    /// <summary>The receiving package's name for an incoming part, copied with everything it relates to when it is new.</summary>
    private string? ImportPart(string part) {
        if (_localCounterparts.TryGetValue(part, out string? counterpart)) {
            if (counterpart == null) Conflict(part, OfficeMergeConflictKind.DeletedAndChanged);
            return counterpart;
        }
        if (_importedParts.TryGetValue(part, out string? known)) return known;
        string extension = Path.GetExtension(part);
        string stem = part.Substring(0, part.Length - extension.Length).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        string name = Local.Package.PartExists(part) ? Local.Package.NumberedPartName(stem, extension) : part;
        _importedParts.Add(part, name);

        byte[] content;
        if (Incoming.Root(part) is { } root) {
            var copy = new XDocument(root.Document!);
            _format.Import(this, part, copy.Root!);
            content = OfficeMergeVersion.Serialize(copy);
        } else {
            content = Incoming.Package.ReadPartBytes(part);
        }
        Local.Package.CreateBinaryPart(name, Incoming.Package.GetContentType(part), content);
        foreach (OfficeOpcRelationship relationship in Incoming.Relationships(part).Values) ImportRelationship(part, relationship, name, relationship.Id);
        return name;
    }

    /// <summary>Declares the prefixes a copied element uses, and keeps readers that don't know them able to skip them.</summary>
    private void CarryNamespaces(Scope scope, XElement source, XElement copy) {
        XElement incomingRoot = Incoming.Root(scope.Incoming)!, localRoot = Local.Root(scope.Local)!;
        var prefixes = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement element in source.DescendantsAndSelf()) {
            if (source.GetPrefixOfNamespace(element.Name.Namespace) is { } own) prefixes.Add(own);
            foreach (XAttribute attribute in element.Attributes()) {
                if (attribute.Name == "Requires" || attribute.Name == Compatibility + "Ignorable") {
                    foreach (string prefix in attribute.Value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) prefixes.Add(prefix);
                } else if (!attribute.IsNamespaceDeclaration && attribute.Name.Namespace != XNamespace.None && attribute.Name.Namespace != XNamespace.Xml
                    && source.GetPrefixOfNamespace(attribute.Name.Namespace) is { } used) prefixes.Add(used);
            }
        }
        string[] ignorable = Ignorable(incomingRoot);
        foreach (string prefix in prefixes.OrderBy(static prefix => prefix, StringComparer.Ordinal)) {
            if (source.GetNamespaceOfPrefix(prefix) is not { } uri) continue;
            XNamespace? existing = localRoot.GetNamespaceOfPrefix(prefix);
            if (existing == null) {
                localRoot.SetAttributeValue(XNamespace.Xmlns + prefix, uri.NamespaceName);
                if (ignorable.Contains(prefix)) {
                    if (localRoot.GetPrefixOfNamespace(Compatibility) == null) localRoot.SetAttributeValue(XNamespace.Xmlns + "mc", Compatibility.NamespaceName);
                    localRoot.SetAttributeValue(Compatibility + "Ignorable", string.Join(" ", Ignorable(localRoot).Concat(new[] { prefix })));
                }
            } else if (existing != uri) {
                copy.SetAttributeValue(XNamespace.Xmlns + prefix, uri.NamespaceName);
            }
        }

        static string[] Ignorable(XElement root) => ((string?)root.Attribute(Compatibility + "Ignorable"))?.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries) ?? Array.Empty<string>();
    }

    // ---- Cleaning up -----------------------------------------------------------------------------------------------

    private HashSet<string> Mentioned(string part) {
        var mentioned = new HashSet<string>(StringComparer.Ordinal);
        if (Local.Root(part) is not { } root) return mentioned;
        foreach (XElement element in root.DescendantsAndSelf()) {
            foreach (XAttribute attribute in element.Attributes()) if (OfficeMergeVersion.IsRelationshipAttribute(attribute)) mentioned.Add(attribute.Value);
        }
        return mentioned;
    }

    private void RemoveRelationship(string part, string id) {
        OfficeXmlTree tree = Local.Package.GetRelationships(part);
        for (int node = tree.FirstChildOf(tree.Root); node != OfficeXmlTree.NoNode; node = tree.NextSiblingOf(node)) {
            if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Element || tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id") != id) continue;
            tree.Remove(node);
            break;
        }
        Local.ForgetRelationships(part);
    }

    /// <summary>Removes the parts that only removed content led to.</summary>
    private void RemoveAbandonedParts(Dictionary<string, HashSet<string>> mentionedBefore, HashSet<string> before) {
        foreach (string part in _changed) {
            if (!mentionedBefore.TryGetValue(part, out HashSet<string>? earlier)) continue;
            HashSet<string> now = Mentioned(part);
            foreach (string id in earlier) if (!now.Contains(id)) RemoveRelationship(part, id);
        }
        HashSet<string> after = Reachable();
        foreach (string part in before) {
            if (after.Contains(part) || !Local.Package.PartExists(part)) continue;
            string relationships = OfficeOpcPartNames.GetRelationshipsPartName(part);
            Local.Package.DeletePart(part);
            if (Local.Package.PartExists(relationships)) Local.Package.DeletePart(relationships);
        }
    }

    private HashSet<string> Reachable() {
        var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var open = new Stack<string?>();
        open.Push(null);
        while (open.Count > 0) {
            string? part = open.Pop();
            if (part != null && !Local.Package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(part))) continue;
            foreach (OfficeOpcRelationship relationship in Local.Package.ReadRelationships(part)) {
                if (relationship.IsExternal || Local.Package.GetRelationshipTarget(part, relationship.Id) is not { } target) continue;
                string name = Local.Package.GetPartName(target) ?? target;
                if (reached.Add(name)) open.Push(name);
            }
        }
        return reached;
    }
}
