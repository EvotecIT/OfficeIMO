namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private (int? PageNumber, double? DestinationTop, PdfOpenActionDestinationMode? DestinationMode, double? DestinationLeft, double? DestinationBottom, double? DestinationRight, double? DestinationZoom) GetOutlineDestination(PdfDictionary item,
        System.Threading.CancellationToken cancellationToken) {
        if (item.Items.TryGetValue("Dest", out var destObj) &&
            TryReadDestinationOrNamedDestination(destObj, out int? pageNumber, out double? destinationTop, out PdfOpenActionDestinationMode? destinationMode, out double? destinationLeft, out double? destinationBottom, out double? destinationRight, out double? destinationZoom, cancellationToken)) {
            return (pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom);
        }

        if (item.Items.TryGetValue("A", out var actionObject) &&
            ResolveObject(actionObject) is PdfDictionary action &&
            action.Get<PdfName>("S")?.Name == "GoTo" &&
            action.Items.TryGetValue("D", out var actionDestination) &&
            TryReadDestinationOrNamedDestination(actionDestination, out pageNumber, out destinationTop, out destinationMode, out destinationLeft, out destinationBottom, out destinationRight, out destinationZoom, cancellationToken)) {
            return (pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom);
        }

        return (null, null, null, null, null, null, null);
    }

    private NamedDestinationIndex ExtractNamedDestinations(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? catalog = FindCatalog();
        if (catalog is null) {
            return NamedDestinationIndex.Empty;
        }

        PdfDictionary? directDestinations = catalog.Items.TryGetValue("Dests", out var directDests)
            ? ResolveDict(directDests)
            : null;
        PdfObject? namedDestinationTree = null;
        if (catalog.Items.TryGetValue("Names", out var namesObject) &&
            ResolveDict(namesObject) is PdfDictionary namesDictionary) {
            namesDictionary.Items.TryGetValue("Dests", out namedDestinationTree);
        }
        if (directDestinations is null && namedDestinationTree is null) {
            return NamedDestinationIndex.Empty;
        }

        var result = new NamedDestinationIndex();
        if (directDestinations is not null) {
            foreach (var entry in directDestinations.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (TryCreateNamedDestination(entry.Key, entry.Value, out var destination, cancellationToken)) {
                    AddNamedDestination(result, destination, PdfNamedDestinationTokenKind.Name);
                }
            }
        }

        if (namedDestinationTree is not null) {
            int traversedNameTreeNodes = 0;
            AddNamedDestinationsFromNameTree(namedDestinationTree, result, new HashSet<int>(), 0, ref traversedNameTreeNodes, cancellationToken);
        }

        return result;
    }

    private void AddNamedDestinationsFromNameTree(
        PdfObject treeObject,
        NamedDestinationIndex result,
        HashSet<int> visitedReferences,
        int depth,
        ref int traversedNodes,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EnsureNameTreeBudget(depth, traversedNodes);
        if (treeObject is PdfReference reference) {
            if (!visitedReferences.Add(reference.ObjectNumber)) {
                return;
            }

            EnsureNameTreeBudget(depth, ++traversedNodes);
            if (!PdfObjectLookup.TryGet(_objects, reference, out var indirect)) {
                return;
            }

            treeObject = indirect.Value;
        }

        if (treeObject is not PdfDictionary tree) {
            return;
        }

        if (tree.Items.TryGetValue("Names", out var destinationNamesObject) &&
            ResolveArray(destinationNamesObject) is PdfArray destinationNames) {
            for (int i = 0; i + 1 < destinationNames.Items.Count; i += 2) {
                cancellationToken.ThrowIfCancellationRequested();
                if (TryReadDestinationName(destinationNames.Items[i], out string? name, out _) &&
                    TryCreateNamedDestination(name!, destinationNames.Items[i + 1], out var destination, cancellationToken)) {
                    AddNamedDestination(result, destination, PdfNamedDestinationTokenKind.String);
                }
            }
        }

        if (tree.Items.TryGetValue("Kids", out var kidsObject) &&
            ResolveArray(kidsObject) is PdfArray kids) {
            foreach (var kid in kids.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                AddNamedDestinationsFromNameTree(kid, result, visitedReferences, depth + 1, ref traversedNodes, cancellationToken);
            }
        }
    }

    private void EnsureNameTreeBudget(int depth, int traversedNodes) {
        if (depth > _options.Limits.MaxNameTreeDepth) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxNameTreeDepth), _options.Limits.MaxNameTreeDepth, depth);
        }

        if (traversedNodes > _options.Limits.MaxNameTreeNodes) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxNameTreeNodes), _options.Limits.MaxNameTreeNodes, traversedNodes);
        }
    }

    private static void AddNamedDestination(NamedDestinationIndex index, PdfNamedDestination destination, PdfNamedDestinationTokenKind kind) =>
        index.Add(destination, kind);

    private bool TryReadDestinationName(PdfObject obj, out string? name, out PdfNamedDestinationTokenKind kind) {
        PdfObject? resolved = ResolveObject(obj);
        if (resolved is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("D", out var explicitDestination)) {
            resolved = ResolveObject(explicitDestination);
        }

        switch (resolved) {
            case PdfStringObj text:
                name = text.Value;
                kind = PdfNamedDestinationTokenKind.String;
                return !string.IsNullOrEmpty(name);
            case PdfName pdfName:
                name = pdfName.Name;
                kind = PdfNamedDestinationTokenKind.Name;
                return !string.IsNullOrEmpty(name);
            default:
                name = null;
                kind = PdfNamedDestinationTokenKind.None;
                return false;
        }
    }

    /// <summary>The destination that a name or a string refers to, or null when the value is neither or the file doesn't define it.</summary>
    internal PdfNamedDestination? FindNamedDestination(PdfObject destination) =>
        TryReadDestinationName(destination, out string? name, out PdfNamedDestinationTokenKind kind) &&
        _namedDestinationsFeature.GetValue().TryGet(name!, kind, out PdfNamedDestination? found) ? found : null;

    private bool TryCreateNamedDestination(string name, PdfObject destinationObject, out PdfNamedDestination destination,
        System.Threading.CancellationToken cancellationToken) {
        destination = null!;
        if (string.IsNullOrEmpty(name) ||
            !TryReadDestination(destinationObject, out int? pageNumber, out double? destinationTop, out PdfOpenActionDestinationMode? destinationMode, out double? destinationLeft, out double? destinationBottom, out double? destinationRight, out double? destinationZoom, cancellationToken)) {
            return false;
        }

        destination = new PdfNamedDestination(name, pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom);
        return true;
    }

    private bool TryReadDestinationOrNamedDestination(
        PdfObject destinationObject,
        out int? pageNumber,
        out double? destinationTop,
        out PdfOpenActionDestinationMode? destinationMode,
        out double? destinationLeft,
        out double? destinationBottom,
        out double? destinationRight,
        out double? destinationZoom,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (TryReadDestination(destinationObject, out pageNumber, out destinationTop, out destinationMode, out destinationLeft, out destinationBottom, out destinationRight, out destinationZoom, cancellationToken)) {
            return true;
        }

        if (TryReadDestinationName(destinationObject, out string? name, out var kind)) {
            if (_namedDestinationsFeature.GetValue().TryGet(name!, kind, out PdfNamedDestination? found) && found is PdfNamedDestination destination) {
                pageNumber = destination.PageNumber;
                destinationTop = destination.DestinationTop;
                destinationMode = destination.DestinationMode;
                destinationLeft = destination.DestinationLeft;
                destinationBottom = destination.DestinationBottom;
                destinationRight = destination.DestinationRight;
                destinationZoom = destination.DestinationZoom;
                return true;
            }
        }

        pageNumber = null;
        destinationTop = null;
        destinationMode = null;
        destinationLeft = null;
        destinationBottom = null;
        destinationRight = null;
        destinationZoom = null;
        return false;
    }

    private bool TryReadDestination(
        PdfObject destinationObject,
        out int? pageNumber,
        out double? destinationTop,
        out PdfOpenActionDestinationMode? destinationMode,
        out double? destinationLeft,
        out double? destinationBottom,
        out double? destinationRight,
        out double? destinationZoom,
        System.Threading.CancellationToken cancellationToken) {
        pageNumber = null;
        destinationTop = null;
        destinationMode = null;
        destinationLeft = null;
        destinationBottom = null;
        destinationRight = null;
        destinationZoom = null;

        PdfObject? resolved = ResolveObject(destinationObject);
        if (resolved is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("D", out var explicitDestination)) {
            resolved = ResolveObject(explicitDestination);
        }

        if (resolved is not PdfArray destination || destination.Items.Count == 0) {
            return false;
        }

        if (destination.Items[0] is PdfReference pageRef) {
            pageNumber = GetPageNumberForObject(pageRef.ObjectNumber, cancellationToken);
        }

        if (destination.Items.Count > 1 && ResolveObject(destination.Items[1]) is PdfName fitName) {
            switch (fitName.Name) {
                case "XYZ":
                    destinationMode = PdfOpenActionDestinationMode.Xyz;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber xyzLeft) {
                        destinationLeft = xyzLeft.Value;
                    }

                    if (destination.Items.Count > 3 && ResolveObject(destination.Items[3]) is PdfNumber xyzTop) {
                        destinationTop = xyzTop.Value;
                    }

                    if (destination.Items.Count > 4 && ResolveObject(destination.Items[4]) is PdfNumber xyzZoom) {
                        destinationZoom = xyzZoom.Value;
                    }

                    break;
                case "Fit":
                    destinationMode = PdfOpenActionDestinationMode.Fit;
                    break;
                case "FitH":
                    destinationMode = PdfOpenActionDestinationMode.FitHorizontal;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitTop) {
                        destinationTop = fitTop.Value;
                    }

                    break;
                case "FitV":
                    destinationMode = PdfOpenActionDestinationMode.FitVertical;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitLeft) {
                        destinationLeft = fitLeft.Value;
                    }

                    break;
                case "FitR":
                    destinationMode = PdfOpenActionDestinationMode.FitRectangle;
                    if (destination.Items.Count > 5) {
                        if (ResolveObject(destination.Items[2]) is PdfNumber left) {
                            destinationLeft = left.Value;
                        }

                        if (ResolveObject(destination.Items[3]) is PdfNumber bottom) {
                            destinationBottom = bottom.Value;
                        }

                        if (ResolveObject(destination.Items[4]) is PdfNumber right) {
                            destinationRight = right.Value;
                        }

                        if (ResolveObject(destination.Items[5]) is PdfNumber top) {
                            destinationTop = top.Value;
                        }
                    }

                    break;
                case "FitB":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBox;
                    break;
                case "FitBH":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBoxHorizontal;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitBoundingTop) {
                        destinationTop = fitBoundingTop.Value;
                    }

                    break;
                case "FitBV":
                    destinationMode = PdfOpenActionDestinationMode.FitBoundingBoxVertical;
                    if (destination.Items.Count > 2 && ResolveObject(destination.Items[2]) is PdfNumber fitBoundingLeft) {
                        destinationLeft = fitBoundingLeft.Value;
                    }

                    break;
                default:
                    if (destination.Items.Count > 3 && ResolveObject(destination.Items[3]) is PdfNumber fallbackTop) {
                        destinationTop = fallbackTop.Value;
                    }

                    break;
            }
        }

        return true;
    }

    private enum PdfNamedDestinationTokenKind {
        None,
        Name,
        String
    }

    internal int? GetPageNumberForObject(int objectNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Dictionary<int, int>? pageNumbers = System.Threading.Volatile.Read(ref _pageNumberByObject);
        if (pageNumbers is null) {
            var built = new Dictionary<int, int>(Pages.Count);
            for (int i = 0; i < Pages.Count; i++) {
                if ((i & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                int pageObjectNumber = Pages[i].ObjectNumber;
                if (!built.ContainsKey(pageObjectNumber)) {
                    built[pageObjectNumber] = i + 1;
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            pageNumbers = System.Threading.Interlocked.CompareExchange(ref _pageNumberByObject, built, null) ?? built;
        }

        return pageNumbers.TryGetValue(objectNumber, out int pageNumber) ? pageNumber : null;
    }

    /// <summary>Named destinations in catalog order with the first definition of each name indexed by token kind.</summary>
    private sealed class NamedDestinationIndex {
        internal static readonly NamedDestinationIndex Empty = new();
        private readonly List<PdfNamedDestination> _destinations = new();
        private Dictionary<string, PdfNamedDestination>? _byName;
        private Dictionary<string, PdfNamedDestination>? _byString;
        private IReadOnlyList<PdfNamedDestination>? _readOnlyDestinations;

        internal IReadOnlyList<PdfNamedDestination> Destinations => _readOnlyDestinations ??= _destinations.Count == 0
            ? Array.Empty<PdfNamedDestination>()
            : _destinations.AsReadOnly();

        internal void Add(PdfNamedDestination destination, PdfNamedDestinationTokenKind kind) {
            _destinations.Add(destination);
            Dictionary<string, PdfNamedDestination> lookup = kind == PdfNamedDestinationTokenKind.String
                ? _byString ??= new Dictionary<string, PdfNamedDestination>(StringComparer.Ordinal)
                : _byName ??= new Dictionary<string, PdfNamedDestination>(StringComparer.Ordinal);
            if (!lookup.ContainsKey(destination.Name)) {
                lookup[destination.Name] = destination;
            }
        }

        internal bool TryGet(string name, PdfNamedDestinationTokenKind kind, out PdfNamedDestination? destination) {
            Dictionary<string, PdfNamedDestination>? lookup = kind == PdfNamedDestinationTokenKind.String ? _byString : _byName;
            destination = null;
            return lookup is not null && lookup.TryGetValue(name, out destination);
        }
    }
}
