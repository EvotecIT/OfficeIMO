namespace OfficeIMO.Pdf;

internal static partial class PdfTaggedPageOrganizer {
    /// <summary>Where a destination goes: a page object, a destination name, or neither when it cannot be told.</summary>
    internal readonly record struct DestinationTarget(int? Page, string? NameKey, bool IsCyclic = false);

    /// <summary>A bookmark of the source with the parts that decide whether an output keeps it.</summary>
    internal sealed class OutlineNode {
        private string? _removedSentence;

        internal OutlineNode(PdfReference reference, string title) { Reference = reference; Title = title; }

        internal PdfReference Reference { get; }
        internal string Title { get; }
        internal List<OutlineNode>? Children { get; set; }
        internal DestinationTarget? Destination { get; set; }
        internal DestinationTarget? Action { get; set; }
        internal bool HasChainedAction { get; set; }
        internal string RemovedSentence => _removedSentence ??= PdfPageNavigationReport.BookmarkRemoved(Title);
    }

    /// <summary>A node of the source's destination name tree. Kids are in the order of the node's /Kids array.</summary>
    internal sealed class NameTreeNode {
        internal NameTreeNode? Parent { get; set; }
        internal PdfReference? Reference { get; set; }
        internal List<(PdfStringObj Name, PdfObject Value, int? Page)>? Names { get; set; }
        internal List<NameTreeNode>? Kids { get; set; }

        /// <summary>The names in and below this node that the current output keeps.</summary>
        internal int Kept { get; set; }
    }

    /// <summary>
    /// What the source's pages, annotations, destination names, bookmarks and go-to actions have to do with each other, read
    /// once. An output then looks at what belongs to its own pages; the rest of the document stays marked as removed. The
    /// index reads the unedited source, so one index serves every output of a session. Not thread-safe.
    /// </summary>
    internal sealed class NavigationIndex {
        private readonly PdfReadDocument _document;
        private readonly Dictionary<int, PdfIndirectObject> _objects;
        private readonly HashSet<int> _pages;
        private readonly Dictionary<int, List<int>> _pageAnnotations = new();
        private readonly Dictionary<int, List<int>> _sharedAnnotations = new();
        private readonly Dictionary<int, List<string>> _pageNames = new();
        private readonly Dictionary<int, List<NameTreeNode>> _pageNameNodes = new();
        private readonly Dictionary<int, NameTreeNode> _nameNodes = new();
        private readonly HashSet<int> _outlineNumbers = new();
        private readonly List<int> _selected = new();
        private NameTreeNode? _nameTree;
        private int _nameCount;
        private List<OutlineNode>? _outline;
        private Dictionary<int, (DestinationTarget Target, List<int> Owners)>? _plainOwners;
        private List<int>? _otherOwners;

        internal NavigationIndex(PdfReadDocument document, CancellationToken token) {
            _document = document;
            _objects = document.Objects;
            _pages = new HashSet<int>(document.Pages.Select(static page => page.ObjectNumber));
            IndexAnnotations(token);
            IndexNames(token);
            RemovedPages = new HashSet<int>(_pages);
        }

        /// <summary>The pages that are not in the current output.</summary>
        internal HashSet<int> RemovedPages { get; }

        /// <summary>
        /// The destination names, keyed by <see cref="PdfPageExtractor.DestinationNameKey"/>, whose definition goes to a removed
        /// page. Names that cannot be resolved, or that are defined in a name tree this writer cannot traverse, are not
        /// included: they are kept as found.
        /// </summary>
        internal HashSet<string> RemovedNames { get; } = new(StringComparer.Ordinal);

        /// <summary>The annotations of removed pages, to which an output adds those it removes from its own pages.</summary>
        internal HashSet<int> RemovedAnnotations { get; } = new();

        /// <summary>Makes the sets describe an output with these pages.</summary>
        internal void Select(HashSet<int> retainedPages) {
            foreach (int page in _selected) {
                RemovedPages.Add(page);
                foreach (int annotation in AnnotationsOf(page)) RemovedAnnotations.Add(annotation);
                if (_pageNames.TryGetValue(page, out var names)) foreach (string name in names) RemovedNames.Add(name);
                CountNames(page, -1);
            }
            _selected.Clear();
            foreach (int page in retainedPages) {
                _selected.Add(page);
                RemovedPages.Remove(page);
                foreach (int annotation in AnnotationsOf(page)) RemovedAnnotations.Remove(annotation);
                if (_pageNames.TryGetValue(page, out var names)) foreach (string name in names) RemovedNames.Remove(name);
                CountNames(page, 1);
            }
            // An annotation listed by several pages leaves with any of them.
            foreach (var pair in _sharedAnnotations) if (pair.Value.Any(RemovedPages.Contains)) RemovedAnnotations.Add(pair.Key);
        }

        /// <summary>True when a destination provably goes to a removed page; unresolved and non-page destinations do not.</summary>
        internal bool IsRemoved(DestinationTarget target) {
            if (target.IsCyclic) throw new InvalidOperationException("Page organization found a cyclic destination.");
            return target.Page is int page ? RemovedPages.Contains(page) : target.NameKey is not null && RemovedNames.Contains(target.NameKey);
        }

        /// <summary>The root of the destination name tree, or null when there is none that can be traversed.</summary>
        internal NameTreeNode? NameTree => _nameTree;

        /// <summary>The number of names in the tree that the current output does not keep.</summary>
        internal int RemovedTreeNames => _nameCount - (_nameTree?.Kept ?? 0);

        /// <summary>The top-level bookmarks. Throws when the outline is not a plain tree.</summary>
        internal List<OutlineNode> GetOutline(PdfDictionary outlines, CancellationToken token) =>
            _outline ??= ReadSiblings(outlines, token) ?? new List<OutlineNode>();

        /// <summary>
        /// The objects whose actions have to be checked for the current output. A plain go-to action of an annotation on a removed
        /// page, or of a bookmark, is left out: it leaves with its owner, or was removed with the bookmark's destination.
        /// </summary>
        internal IEnumerable<int> GetActionOwners(CancellationToken token) {
            if (_plainOwners is null) IndexOwners(token);
            foreach (int number in _otherOwners!) yield return number;
            foreach (int page in _selected) {
                foreach (int annotation in AnnotationsOf(page)) {
                    if (!_plainOwners!.TryGetValue(annotation, out var action) || !IsRemoved(action.Target)) continue;
                    // A shared action is counted for its first owner, so that one is looked at before this one.
                    foreach (int owner in action.Owners) {
                        yield return owner;
                        if (!_outlineNumbers.Contains(owner)) break;
                    }
                    yield return annotation;
                }
            }
        }

        /// <summary>
        /// True for an object that leaves with a removed page, bookmark or name-tree branch and still goes to a removed page,
        /// which matters only if something else keeps it.
        /// </summary>
        internal bool IsLeaving(int number, HashSet<int> droppedOutlines) =>
            _nameNodes.TryGetValue(number, out var node) && node.Kept == 0 ||
            _plainOwners is not null && _plainOwners.TryGetValue(number, out var action) && !RemovedPages.Contains(number) &&
            (RemovedAnnotations.Contains(number) || droppedOutlines.Contains(number)) && IsRemoved(action.Target);

        private List<int> AnnotationsOf(int page) => _pageAnnotations.TryGetValue(page, out var annotations) ? annotations : NoNumbers;

        private static readonly List<int> NoNumbers = new();

        private void CountNames(int page, int change) {
            if (!_pageNameNodes.TryGetValue(page, out var nodes)) return;
            foreach (var leaf in nodes) for (NameTreeNode? node = leaf; node is not null; node = node.Parent) node.Kept += change;
        }

        private static void Add<T>(Dictionary<int, List<T>> index, int key, T value) {
            if (!index.TryGetValue(key, out var values)) index.Add(key, values = new List<T>());
            values.Add(value);
        }

        private void IndexAnnotations(CancellationToken token) {
            var owners = new Dictionary<int, int>();
            foreach (int page in _pages) {
                token.ThrowIfCancellationRequested();
                foreach (int annotation in AnnotationNumbers(_objects, (PdfDictionary)_objects[page].ReadOnlyValue)) {
                    if (RemovedAnnotations.Add(annotation)) owners.Add(annotation, page);
                    else if (owners[annotation] == page) continue;
                    else if (!_sharedAnnotations.TryGetValue(annotation, out var pages)) _sharedAnnotations.Add(annotation, new List<int> { owners[annotation], page });
                    else pages.Add(page);
                    Add(_pageAnnotations, page, annotation);
                }
            }
        }

        private void IndexNames(CancellationToken token) {
            if (_document.Security.RootObjectNumber is not int root || !_objects.TryGetValue(root, out var rootObject) ||
                rootObject.ReadOnlyValue is not PdfDictionary catalog) return;
            // A name stays when any of its definitions stays, so one that goes nowhere removable is never removed.
            var definitions = new Dictionary<string, List<int>?>(StringComparer.Ordinal);
            if (catalog.Items.TryGetValue("Dests", out var directValue) && PdfObjectLookup.ResolveReadOnly(_objects, directValue) is PdfDictionary direct)
                foreach (var pair in direct.Items) Record(PdfPageExtractor.DestinationNameKey(pair.Key, isNameObject: true), PageOf(pair.Value, token));
            if (catalog.Items.TryGetValue("Names", out var namesValue) && PdfObjectLookup.ResolveReadOnly(_objects, namesValue) is PdfDictionary names &&
                names.Items.TryGetValue("Dests", out var treeValue) && PdfObjectLookup.ResolveReadOnly(_objects, treeValue) is PdfDictionary tree) {
                var nodes = new List<NameTreeNode>();
                if (ReadNameTree(tree, nodes, token)) {
                    _nameTree = nodes[0];
                    foreach (var node in nodes) {
                        if (node.Parent is not null && node.Reference is not null) _nameNodes[node.Reference.ObjectNumber] = node;
                        if (node.Names is null) continue;
                        _nameCount += node.Names.Count;
                        foreach (var entry in node.Names) {
                            Record(PdfPageExtractor.DestinationNameKey(entry.Name.Value, isNameObject: false), entry.Page);
                            if (entry.Page is int page) Add(_pageNameNodes, page, node);
                            else for (NameTreeNode? owner = node; owner is not null; owner = owner.Parent) owner.Kept++;
                        }
                    }
                }
            }
            foreach (var pair in definitions) {
                if (pair.Value is null) continue;
                RemovedNames.Add(pair.Key);
                foreach (int page in pair.Value) Add(_pageNames, page, pair.Key);
            }

            void Record(string key, int? page) {
                token.ThrowIfCancellationRequested();
                bool known = definitions.TryGetValue(key, out var pages);
                if (page is not int number) definitions[key] = null;
                else if (!known) definitions.Add(key, new List<int>(1) { number });
                else pages?.Add(number);
            }
        }

        private int? PageOf(PdfObject definition, CancellationToken token) =>
            FindDefinitionPage(_objects, definition, token) is int page && _pages.Contains(page) ? page : null;

        /// <summary>Reads the name tree, returning false for one whose shape, depth or size cannot be traversed safely.</summary>
        private bool ReadNameTree(PdfDictionary root, List<NameTreeNode> nodes, CancellationToken token) {
            var visited = new HashSet<PdfDictionary>();
            return Visit(root, null, null, 0);

            bool Visit(PdfDictionary dictionary, PdfReference? reference, NameTreeNode? parent, int depth) {
                token.ThrowIfCancellationRequested();
                if (depth > PdfReadLimits.DefaultMaxNameTreeDepth || nodes.Count >= PdfReadLimits.DefaultMaxNameTreeNodes || !visited.Add(dictionary)) return false;
                var node = new NameTreeNode { Parent = parent, Reference = reference };
                nodes.Add(node);
                if (dictionary.Items.TryGetValue("Names", out var namesValue)) {
                    if (PdfObjectLookup.ResolveReadOnly(_objects, namesValue) is not PdfArray array || array.Items.Count % 2 != 0) return false;
                    node.Names = new List<(PdfStringObj, PdfObject, int?)>(array.Items.Count / 2);
                    for (int index = 0; index < array.Items.Count; index += 2) {
                        if (array.Items[index] is not PdfStringObj name) return false;
                        node.Names.Add((name, array.Items[index + 1], PageOf(array.Items[index + 1], token)));
                    }
                }
                if (dictionary.Items.TryGetValue("Kids", out var kidsValue)) {
                    if (PdfObjectLookup.ResolveReadOnly(_objects, kidsValue) is not PdfArray kids) return false;
                    node.Kids = new List<NameTreeNode>(kids.Items.Count);
                    foreach (var kid in kids.Items) {
                        int position = nodes.Count;
                        if (PdfObjectLookup.ResolveReadOnly(_objects, kid) is not PdfDictionary child || !Visit(child, kid as PdfReference, node, depth + 1)) return false;
                        node.Kids.Add(nodes[position]);
                    }
                }
                return node.Names is not null || node.Kids is not null;
            }
        }

        private List<OutlineNode>? ReadSiblings(PdfDictionary parent, CancellationToken token) {
            List<OutlineNode>? siblings = null;
            PdfObject? next = parent.Items.TryGetValue("First", out var first) ? first : null;
            while (next != null) {
                token.ThrowIfCancellationRequested();
                if (next is not PdfReference reference || !_outlineNumbers.Add(reference.ObjectNumber) ||
                    PdfObjectLookup.ResolveReadOnly(_objects, reference) is not PdfDictionary item)
                    throw new InvalidOperationException("Page organization requires an unambiguous outline tree.");
                next = item.Items.TryGetValue("Next", out var sibling) ? sibling : null;
                var node = new OutlineNode(reference, item.Get<PdfStringObj>("Title")?.Value ?? string.Empty) { Children = ReadSiblings(item, token) };
                if (item.Items.TryGetValue("Dest", out var destination)) node.Destination = ResolveDestination(_objects, destination, token);
                if (item.Items.TryGetValue("A", out var action) && PdfObjectLookup.ResolveReadOnly(_objects, action) is PdfDictionary actionDictionary &&
                    actionDictionary.Get<PdfName>("S")?.Name == "GoTo" && actionDictionary.Items.TryGetValue("D", out var target)) {
                    node.Action = ResolveDestination(_objects, target, token);
                    node.HasChainedAction = actionDictionary.Items.ContainsKey("Next");
                }
                (siblings ??= new List<OutlineNode>()).Add(node);
            }
            return siblings;
        }

        private void IndexOwners(CancellationToken token) {
            var annotations = new HashSet<int>(_pageAnnotations.Values.SelectMany(static numbers => numbers));
            var plainOwners = new Dictionary<int, (DestinationTarget, List<int>)>();
            var otherOwners = new List<int>();
            var plainActions = new Dictionary<PdfDictionary, List<int>>();
            var otherActions = new HashSet<PdfDictionary>();
            foreach (int number in _document.GetPageActionOwners(token)) {
                token.ThrowIfCancellationRequested();
                if (_objects[number].ReadOnlyValue is not PdfDictionary owner) continue;
                bool hasAdditional = owner.Items.TryGetValue("AA", out var additional), hasOpenAction = owner.Items.TryGetValue("OpenAction", out var openAction);
                bool hasAction = owner.Items.TryGetValue("A", out var action);
                if (!hasAdditional && !hasOpenAction && hasAction &&
                    PdfObjectLookup.ResolveReadOnly(_objects, action) is PdfDictionary plain && !plain.Items.ContainsKey("Next")) {
                    if (!plainActions.TryGetValue(plain, out var owners)) plainActions.Add(plain, owners = new List<int>(1));
                    owners.Add(number);
                    continue;
                }
                otherOwners.Add(number);
                if (hasAction) CollectChain(action!);
                if (hasOpenAction) CollectChain(openAction!);
                if (hasAdditional && PdfObjectLookup.ResolveReadOnly(_objects, additional) is PdfDictionary actions)
                    foreach (var item in actions.Items.Values) CollectChain(item);
            }
            foreach (var pair in plainActions) {
                token.ThrowIfCancellationRequested();
                PdfDictionary action = pair.Key;
                var target = action.Get<PdfName>("S")?.Name == "GoTo" && action.Items.TryGetValue("D", out var destination)
                    ? ResolveDestination(_objects, destination, token) : default;
                // An action counts once wherever it is used, so one that a chain or an object without a single page also uses is always checked.
                if (target.IsCyclic || otherActions.Contains(action) || !pair.Value.All(HasOnePlace)) otherOwners.AddRange(pair.Value);
                else foreach (int number in pair.Value) plainOwners.Add(number, (target, pair.Value));
            }
            _otherOwners = otherOwners;
            _plainOwners = plainOwners;

            bool HasOnePlace(int number) => _outlineNumbers.Contains(number) || annotations.Contains(number) && !_sharedAnnotations.ContainsKey(number);

            void CollectChain(PdfObject value) {
                var resolved = PdfObjectLookup.ResolveReadOnly(_objects, value);
                if (resolved is PdfArray array) foreach (var item in array.Items) CollectChain(item);
                else if (resolved is PdfDictionary action && otherActions.Add(action) && action.Items.TryGetValue("Next", out var next)) CollectChain(next);
            }
        }
    }

    /// <summary>Follows a destination to its page or name.</summary>
    private static DestinationTarget ResolveDestination(Dictionary<int, PdfIndirectObject> objects, PdfObject destination, CancellationToken token) {
        HashSet<PdfObject>? seen = null;
        while (true) {
            token.ThrowIfCancellationRequested();
            var resolved = PdfObjectLookup.ResolveReadOnly(objects, destination);
            if (resolved is PdfDictionary dictionary && dictionary.Items.TryGetValue("D", out var inner)) {
                if (!(seen ??= new HashSet<PdfObject>()).Add(destination)) return new DestinationTarget(null, null, IsCyclic: true);
                destination = inner; continue;
            }
            return resolved switch {
                PdfArray array => new DestinationTarget(array.Items.Count > 0 && array.Items[0] is PdfReference page ? page.ObjectNumber : null, null),
                PdfName name => new DestinationTarget(null, PdfPageExtractor.DestinationNameKey(name.Name, isNameObject: true)),
                PdfStringObj text => new DestinationTarget(null, PdfPageExtractor.DestinationNameKey(text.Value, isNameObject: false)),
                _ => default
            };
        }
    }

    /// <summary>Returns the page object that a named destination's definition goes to, or null when it names none.</summary>
    private static int? FindDefinitionPage(Dictionary<int, PdfIndirectObject> objects, PdfObject definition, CancellationToken token) {
        HashSet<PdfObject>? seen = null;
        PdfObject? current = definition;
        while (current is not null) {
            token.ThrowIfCancellationRequested();
            var resolved = PdfObjectLookup.ResolveReadOnly(objects, current);
            if (resolved is PdfDictionary dictionary) {
                if (!(seen ??= new HashSet<PdfObject>()).Add(current)) return null;
                current = dictionary.Items.TryGetValue("D", out var inner) ? inner : null; continue;
            }
            return resolved is PdfArray array && array.Items.Count > 0 && array.Items[0] is PdfReference page ? page.ObjectNumber : null;
        }
        return null;
    }
}
