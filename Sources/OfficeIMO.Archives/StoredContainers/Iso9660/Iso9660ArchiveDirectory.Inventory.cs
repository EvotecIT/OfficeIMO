using System.Globalization;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

internal sealed partial class Iso9660ArchiveDirectory {
    private sealed class Node {
        internal Node(Member? member, Directory? directory) {
            Member = member; Directory = directory;
        }
        internal Member? Member { get; }
        internal Directory? Directory { get; }
        internal Iso9660RockRidge? Attributes => Member?.Record.RockRidge?.Child != null ? Directory!.Dot.RockRidge : Member?.Attributes;
        internal string PrimaryName {
            get {
                var record = Member!.Record;
                return Directory == null ? record.Name : record.Identifier;
            }
        }
        internal string? AlternateName => (Member!.Attributes ?? Member.Record.RockRidge)?.Name;
        internal List<Node> Children { get; } = new();
        internal int PhysicalIdentity { get; set; }
    }

    private Node LogicalTree(Tree tree) {
        var root = new Node(null, tree.Root);
        var visited = new HashSet<uint> { tree.Root.Reference.Block };
        var pending = new Stack<(Node Node, int Depth)>();
        pending.Push((root, 0));
        while (pending.Count != 0) {
            _token.ThrowIfCancellationRequested();
            var (node, depth) = pending.Pop();
            Directory directory = node.Directory!;
            foreach (Member member in directory.Members) {
                var record = member.Record;
                var rr = member.Attributes;
                if (rr?.Relocated == true) {
                    Directory hidden = tree.Directories[record.Block];
                    if (hidden.DotDot.RockRidge?.Parent == null) {
                        // libisofs hides its relocation container with RE but no PL. It holds only relocated
                        // directories, which stay reachable through their CL placeholders.
                        if (hidden.Members.Any(item => item.Attributes?.Relocated != true))
                            throw Corrupt(record.Offset, "a relocated directory with a PL parent");
                        if (!visited.Add(hidden.Reference.Block))
                            throw Corrupt(record.Offset, "a directory hierarchy without repeated or cyclic extents");
                    }
                    continue;
                }
                ArchiveLimits.Check(depth + 1L, _index.PathDepth, nameof(ArchiveReaderOptions.MaxPathDepth));
                Directory? child = null;
                if (rr?.Child is uint target) {
                    if (!tree.Directories.TryGetValue(target, out child) || child.Reference.RockRidge?.Relocated != true ||
                        child.DotDot.RockRidge?.Parent != directory.Reference.Block)
                        throw Corrupt(record.Offset, "a CL target marked RE with a PL reference to its logical parent");
                } else if (record.IsDirectory) child = tree.Directories[record.Block];
                if (child != null) {
                    if (!visited.Add(child.Reference.Block))
                        throw Corrupt(record.Offset, "a directory hierarchy without repeated or cyclic extents");
                    if (rr?.Child == null && child.DotDot.RockRidge?.Parent != null)
                        throw Corrupt(child.DotDot.Offset, "a PL reference only for a relocated directory");
                    if (rr?.Child == null && child.Members.Count > 0 && child.Members.All(item => item.Attributes?.Relocated == true)) {
                        continue;
                    }
                }
                var entry = new Node(member, child);
                node.Children.Add(entry);
                if (child != null) pending.Push((entry, depth + 1));
            }
        }
        if (visited.Count != tree.Directories.Count)
            throw Corrupt(tree.Root.Reference.Offset, "a logical CL reference for every relocated directory");
        return root;
    }

    private void Publish(Tree primary, Tree? joliet) {
        if (primary.Susp?.HasRockRidge != true || joliet == null) {
            Publish(LogicalTree(primary.Susp?.HasRockRidge == true ? primary : joliet ?? primary), null);
            return;
        }
        Node authored = LogicalTree(primary);
        Node unicode = LogicalTree(joliet);
        var signatures = new Dictionary<string, int>(StringComparer.Ordinal);
        Identify(authored, signatures);
        Identify(unicode, signatures);
        Publish(authored, unicode);
    }

    // ISO does not provide a cross-tree identifier for directories. Shared nonempty payload section lists
    // identify files, and their matching descendant geometry can identify directories after a name change.
    private void Identify(Node root, Dictionary<string, int> signatures) {
        var nodes = new List<Node> { root };
        for (int i = 0; i < nodes.Count; i++) nodes.AddRange(nodes[i].Children);
        for (int i = nodes.Count - 1; i >= 0; i--) {
            _token.ThrowIfCancellationRequested();
            Node node = nodes[i];
            string key;
            if (node.Directory != null) {
                var ids = node.Children.Select(child => child.PhysicalIdentity).Where(id => id != 0).OrderBy(id => id).ToArray();
                if (ids.Length == 0) continue;
                key = "D" + string.Join(",", ids.Select(id => id.ToString(CultureInfo.InvariantCulture)));
            } else {
                Member member = node.Member!;
                if (member.Length == 0) continue;
                key = (member.Record.IsAssociated ? "A" : "F") +
                    string.Join(",", member.Extents.Select(extent => extent.Offset.ToString(CultureInfo.InvariantCulture) + ":" +
                        extent.Length.ToString(CultureInfo.InvariantCulture)));
            }
            if (!signatures.TryGetValue(key, out int identity)) {
                _index.ChargeMetadata(64 + 2L * key.Length);
                signatures.Add(key, identity = signatures.Count + 1);
            }
            node.PhysicalIdentity = identity;
        }
    }

    private static Dictionary<Node, Node> MatchChildren(Node primary, Node joliet) {
        var matches = new Dictionary<Node, Node>();
        var candidates = new HashSet<Node>(joliet.Children);
        Match(primary.Children, candidates, matches, node => node.PhysicalIdentity == 0 ? (int?)null : node.PhysicalIdentity);
        Match(primary.Children, candidates, matches, node => (node.Directory != null, node.Member!.Record.IsAssociated,
            (node.AlternateName ?? node.PrimaryName).ToUpperInvariant()));
        return matches;
    }

    private static void Match<TKey>(IEnumerable<Node> primary, HashSet<Node> candidates, Dictionary<Node, Node> matches,
        Func<Node, TKey> key) {
        var left = primary.Where(node => !matches.ContainsKey(node)).ToLookup(key);
        var right = candidates.ToLookup(key);
        foreach (var group in left) {
            if (group.Key == null || group.Count() != 1) continue;
            var options = right[group.Key];
            if (options.Count() != 1) continue;
            Node first = group.First(), second = options.First();
            if (first.PhysicalIdentity != 0 && second.PhysicalIdentity != 0 && first.PhysicalIdentity != second.PhysicalIdentity &&
                first.Directory == null) continue;
            matches.Add(first, second);
            candidates.Remove(second);
        }
    }

    private void Publish(Node root, Node? joliet) {
        var serials = new Dictionary<uint, (string Path, Member Member)>();
        var links = new Dictionary<(long Offset, long Length), (string Path, Member Member)>();
        var pending = new Stack<(Node Node, Node? Supplement, string Parent)>();
        PushChildren(pending, root, joliet, string.Empty);
        while (pending.Count != 0) {
            _token.ThrowIfCancellationRequested();
            var (node, supplement, parent) = pending.Pop();
            Member member = node.Member!;
            var rr = node.Attributes;
            string name = node.AlternateName ?? supplement?.PrimaryName ?? node.PrimaryName;
            if (name.Length == 0 || name is "." or ".." || name.IndexOf('/') >= 0 || name.IndexOf('\\') >= 0)
                throw Corrupt(member.Record.Offset, "one nonempty path component without path separators");
            ArchiveLimits.Check(parent.Length + (long)name.Length + (node.Directory == null ? 0 : 1), _index.PathLength,
                nameof(ArchiveReaderOptions.MaxPathLength));
            string path = parent + name;
            ArchiveEntryKind kind = MemberKind(node);
            string? link = kind == ArchiveEntryKind.SymbolicLink ? rr?.Link ?? ContentLink(member) : null;
            if (kind == ArchiveEntryKind.File && !member.Record.IsAssociated && rr?.Links > 1 && TryFindHardLink(member, path, serials, links, out link))
                kind = ArchiveEntryKind.HardLink;
            long length = kind == ArchiveEntryKind.File ? member.Length : 0;
            ArchiveInspectionDiagnostic? diagnostic = rr?.Compressed == true
                ? new ArchiveInspectionDiagnostic("ISO_ZISOFS", "ISO 9660 zisofs (ZF) compression is unsupported.")
                : rr?.Sparse == true ? new ArchiveInspectionDiagnostic("ISO_SPARSE", "Rock Ridge sparse files are unsupported.")
                : kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
                : new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
            if (kind == ArchiveEntryKind.Directory) path += "/";
            var entry = new ArchiveEntry(_index.Entries.Count, path, null, path, length, null, null, null,
                diagnostic?.Code == "ISO_ZISOFS" ? ArchiveCompression.Unknown : ArchiveCompression.Stored,
                null, null, null, null, null, null, diagnostic, compressedLength: member.Length,
                lastWriteTime: rr?.Time(1) ?? (member.Record.RockRidge?.Child != null ? node.Directory!.Dot.Time : member.Record.Time),
                kind: kind, linkTarget: link, unixMode: rr?.Mode is uint mode ? (int)(mode & 0xFFF) : null) {
                Owner = rr?.Mode.HasValue == true ? new ArchiveOwner(null, null, rr.User, rr.Group) : null,
                IsAssociatedFile = member.Record.IsAssociated,
                UnixLinkCount = rr?.Links,
                UnixDeviceNumber = (rr?.Mode & 0xF000) is 0x2000 or 0x6000 ? rr!.Device : null,
                CreationTime = rr?.Time(0),
                LastAccessTime = rr?.Time(2),
                LastAttributeChangeTime = rr?.Time(3),
                LastBackupTime = rr?.Time(4),
                ExpirationTime = rr?.Time(5),
                EffectiveTime = rr?.Time(6),
                LinkKind = kind == ArchiveEntryKind.SymbolicLink ? ArchiveLinkKind.SymbolicLink
                    : kind == ArchiveEntryKind.HardLink ? ArchiveLinkKind.HardLink : null
            };
            _index.AddIsoMember(entry, length == 0 ? Array.Empty<(long, long)>() : member.Extents);
            PushChildren(pending, node, supplement, path);
        }
    }

    private const int MaximumContentLinkBytes = 4096;

    private string ContentLink(Member member) {
        var data = new byte[(int)member.Length];
        Fill(member.Extents[0].Offset, data, data.Length);
        try {
            string target = RockRidgeEncoding.GetString(data);
            if (target.IndexOf('\0') < 0) return target;
        } catch (System.Text.DecoderFallbackException) {
        }
        throw Corrupt(member.Extents[0].Offset, "a UTF-8 symbolic link target");
    }

    private static void PushChildren(Stack<(Node Node, Node? Supplement, string Parent)> pending, Node node, Node? supplement, string path) {
        var matches = supplement == null ? null : MatchChildren(node, supplement);
        for (int i = node.Children.Count - 1; i >= 0; i--) {
            Node child = node.Children[i];
            Node? match = null;
            matches?.TryGetValue(child, out match);
            pending.Push((child, match, path));
        }
    }

    private static ArchiveEntryKind MemberKind(Node node) {
        var rr = node.Attributes;
        uint? type = rr?.Mode & 0xF000;
        long offset = node.Member!.Record.Offset;
        if (node.Directory != null) {
            if (type is not (null or 0 or 0x4000)) throw Corrupt(offset, "Rock Ridge directory mode on a directory");
            return ArchiveEntryKind.Directory;
        }
        if (type == 0xA000 || type is null or 0 && rr?.Link != null) {
            // The macOS writer omits SL and stores the target as the link's content instead.
            if (rr?.Link == null && (node.Member.Length is <= 0 or > MaximumContentLinkBytes || node.Member.Extents.Count != 1))
                throw Corrupt(offset, "an SL target for the Rock Ridge symbolic link");
            return ArchiveEntryKind.SymbolicLink;
        }
        if (type is 0x2000 or 0x6000 && rr?.Device == null) throw Corrupt(offset, "a PN device number for the Rock Ridge device");
        return type switch {
            null or 0 or 0x8000 => ArchiveEntryKind.File,
            0x1000 or 0x2000 or 0x6000 or 0xC000 => ArchiveEntryKind.Special,
            _ => throw Corrupt(offset, "a valid Rock Ridge file type")
        };
    }

    private static bool TryFindHardLink(Member member, string path, Dictionary<uint, (string Path, Member Member)> serials,
        Dictionary<(long Offset, long Length), (string Path, Member Member)> links, out string? target) {
        target = null;
        var rr = member.Attributes!;
        (string Path, Member Member) prior;
        if (rr.Serial != 0) {
            if (!serials.TryGetValue(rr.Serial, out prior)) {
                serials.Add(rr.Serial, (path, member));
                return false;
            }
        } else {
            if (member.Length == 0) return false;
            var key = member.Extents[0];
            if (!links.TryGetValue(key, out prior)) {
                links.Add(key, (path, member));
                return false;
            }
        }
        if (prior.Member.Attributes!.Links != rr.Links || prior.Member.Attributes.Mode != rr.Mode ||
            prior.Member.Attributes.User != rr.User || prior.Member.Attributes.Group != rr.Group ||
            (member.Length != 0 || prior.Member.Length != 0) && !prior.Member.Extents.SequenceEqual(member.Extents))
            throw Corrupt(member.Record.Offset, "matching Rock Ridge hard-link attributes and file extents");
        target = prior.Path;
        return true;
    }
}
