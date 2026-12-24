namespace OfficeIMO.OneNote;

/// <summary>Materializes revision chains for section, page, history, and TOC object spaces.</summary>
internal sealed class OneNoteObjectSpaceMaterializer {
    private static readonly Guid HeaderCellObjectSpaceId = new Guid("111E4CF3-7FEF-4087-AF6A-B9544ACD334D");
    private readonly Dictionary<OneNoteExtendedGuid, OneNoteRevisionManifest> _revisions;
    private readonly Dictionary<OneNoteExtendedGuid, List<OneNoteRevisionManifest>> _spaces;
    private readonly Dictionary<OneNoteExtendedGuid, List<OneNoteRevisionStoreObject>> _objectsByRevision;
    private readonly Dictionary<string, OneNoteMaterializedObjectSpace> _cache = new Dictionary<string, OneNoteMaterializedObjectSpace>(StringComparer.Ordinal);
    private readonly Dictionary<Guid, OneNoteFileDataStoreObject> _fileData;
    private readonly HashSet<OneNoteExtendedGuid> _mappedObjectIds = new HashSet<OneNoteExtendedGuid>();
    private readonly Func<string, OneNoteBinaryPayload?>? _externalFiles;
    private readonly Dictionary<(OneNoteExtendedGuid Space, OneNoteExtendedGuid? Context), OneNoteRevisionManifest> _currentRevisions;
    private readonly OneNoteLoadOptions _options;
    private long _remainingWork;

    public OneNoteObjectSpaceMaterializer(OneNoteRevisionStore store, Func<string, OneNoteBinaryPayload?>? externalFiles = null, OneNoteLoadOptions? options = null) {
        _externalFiles = externalFiles;
        _options = options ?? new OneNoteLoadOptions();
        _revisions = store.Revisions.ToDictionary(revision => revision.Id, revision => revision);
        _spaces = store.Revisions.Where(revision => revision.ObjectSpaceId != null)
            .GroupBy(revision => revision.ObjectSpaceId!)
            .ToDictionary(group => group.Key, group => group.ToList());
        _objectsByRevision = store.Objects.Where(item => item.RevisionId != null)
            .GroupBy(item => item.RevisionId!)
            .ToDictionary(group => group.Key, group => group.ToList());
        _fileData = store.FileDataObjects.GroupBy(item => item.Id).ToDictionary(group => group.Key, group => group.Last());

        // Later associations for the same object space, context, and role supersede earlier ones.
        _currentRevisions = new Dictionary<(OneNoteExtendedGuid, OneNoteExtendedGuid?), OneNoteRevisionManifest>();
        foreach (var current in store.Revisions.Where(revision => revision.ObjectSpaceId != null)
            .SelectMany(revision => revision.RoleAssociations.Select(association => (Revision: revision, Association: association)))
            .Where(item => item.Association.Role == 1)
            .OrderBy(item => item.Association.SourceOrder)) {
            _currentRevisions[(current.Revision.ObjectSpaceId!, current.Association.ContextId)] = current.Revision;
        }

        // Every page, conflict, and version is mapped as a full copy of its object space. The allowance covers the
        // stored objects several times over, but not thousands of versions that all depend on the same large revision.
        var storedBuffers = new HashSet<byte[]>();
        long storedBytes = 0;
        foreach (OneNoteRevisionStoreObject item in store.Objects) {
            if (item.RawPropertyBuffer is { } buffer && storedBuffers.Add(buffer)) storedBytes += buffer.Length;
        }
        _remainingWork = _options.MaxObjects / 2 + 4L * (store.Objects.Count + storedBytes / 256) + store.Revisions.Count;
    }

    public OneNoteMaterializedObjectSpace FindCurrentSpaceByRootJcid(uint jcid, string errorCode, string errorMessage) {
        foreach (OneNoteExtendedGuid id in _spaces.Keys) {
            if (id.Identifier == HeaderCellObjectSpaceId && id.Value == 1) continue;
            OneNoteMaterializedObjectSpace? space = TryGetCurrentSpace(id);
            if (space?.GetRoot(1)?.Jcid.Value == jcid) return space;
        }
        throw OneNoteInput.Invalid(errorCode, errorMessage);
    }

    public OneNoteMaterializedObjectSpace? TryGetCurrentSpace(OneNoteExtendedGuid id) => TryGetSpace(id, null);

    internal IReadOnlyCollection<OneNoteExtendedGuid> MappedObjectIds => _mappedObjectIds;

    /// <summary>External file-data references whose <c>.onebin</c> file could not be found or was too large.</summary>
    internal int UnresolvedExternalFiles { get; private set; }

    /// <summary>Attachment files left unread because they resolve outside the onefiles folder or the path filter refused them.</summary>
    internal int RefusedExternalFiles { get; private set; }

    public OneNoteMaterializedObjectSpace? TryGetSpace(OneNoteExtendedGuid id, OneNoteExtendedGuid? contextId) {
        string key = GetSpaceKey(id, contextId);
        if (_cache.TryGetValue(key, out OneNoteMaterializedObjectSpace? cached)) return cached;
        if (!_currentRevisions.TryGetValue((id, contextId), out OneNoteRevisionManifest? current)) return null;
        OneNoteMaterializedObjectSpace result = Materialize(id, current, "current", charge: true);
        _cache[key] = result;
        return result;
    }

    /// <summary>Revisions of an object space in file order, which is the order they were committed.</summary>
    public IReadOnlyList<OneNoteRevisionManifest> GetRevisions(OneNoteExtendedGuid id) =>
        _spaces.TryGetValue(id, out List<OneNoteRevisionManifest>? revisions) ? revisions.AsReadOnly() : Array.Empty<OneNoteRevisionManifest>();

    /// <summary>Materializes an object space as of <paramref name="revision"/> by applying its dependency chain.</summary>
    public OneNoteMaterializedObjectSpace MaterializeRevision(OneNoteRevisionManifest revision) =>
        Materialize(revision.ObjectSpaceId!, revision, "selected");

    private OneNoteMaterializedObjectSpace Materialize(OneNoteExtendedGuid id, OneNoteRevisionManifest revision, string label, bool charge = false) {
        if (revision.IsEncrypted) {
            throw new NotSupportedException(
                $"The {label} OneNote revision for object space '{id}' is encrypted and cannot be materialized. An older plaintext revision will not be substituted (ONENOTE_ENCRYPTED_CURRENT_REVISION).");
        }

        IReadOnlyList<OneNoteRevisionManifest> revisionChain = GetRevisionChain(revision);
        OneNoteRevisionManifest? encryptedDependency = revisionChain.FirstOrDefault(item => item.IsEncrypted);
        if (encryptedDependency != null) {
            throw new NotSupportedException(
                $"The {label} OneNote revision for object space '{id}' depends on encrypted revision '{encryptedDependency.Id}' and cannot be materialized safely (ONENOTE_ENCRYPTED_REVISION_DEPENDENCY).");
        }

        if (charge) ChargeWork(revisionChain);

        var objects = new Dictionary<OneNoteExtendedGuid, OneNoteRevisionStoreObject>();
        var roots = new Dictionary<uint, OneNoteExtendedGuid>();
        foreach (OneNoteRevisionManifest item in revisionChain) {
            if (_objectsByRevision.TryGetValue(item.Id, out List<OneNoteRevisionStoreObject>? declarations)) {
                foreach (OneNoteRevisionStoreObject declaration in declarations) objects[declaration.Id] = declaration;
            }
            foreach (OneNoteRootObjectReference root in item.RootObjects) roots[root.Role] = root.ObjectId;
        }
        return new OneNoteMaterializedObjectSpace(revision, objects, roots, objectId => _mappedObjectIds.Add(objectId));
    }

    private void ChargeWork(IReadOnlyList<OneNoteRevisionManifest> revisionChain) {
        foreach (OneNoteRevisionManifest item in revisionChain) {
            _remainingWork--;
            if (_objectsByRevision.TryGetValue(item.Id, out List<OneNoteRevisionStoreObject>? declarations)) {
                foreach (OneNoteRevisionStoreObject declaration in declarations) {
                    _remainingWork -= 1 + (declaration.RawPropertyBuffer?.Length ?? 0) / 256;
                }
            }
            if (_remainingWork < 0) {
                throw OneNoteInput.Limit("ONENOTE_MATERIALIZED_OBJECT_LIMIT", nameof(OneNoteLoadOptions.MaxObjects), _options.MaxObjects,
                    "The pages and versions of the section repeat far more objects than the configured object limit allows.");
            }
        }
    }

    public static string GetSpaceKey(OneNoteExtendedGuid id, OneNoteExtendedGuid? contextId) {
        return id.ToString() + "|" + (contextId?.ToString() ?? "default");
    }

    public IReadOnlyList<OneNoteRevisionManifest> GetRevisionChain(OneNoteRevisionManifest revision) {
        var reversed = new List<OneNoteRevisionManifest>();
        var visited = new HashSet<OneNoteExtendedGuid>();
        OneNoteRevisionManifest? current = revision;
        while (current != null && visited.Add(current.Id)) {
            reversed.Add(current);
            current = current.DependencyId != null && _revisions.TryGetValue(current.DependencyId, out OneNoteRevisionManifest? dependency)
                ? dependency
                : null;
        }
        reversed.Reverse();
        return reversed.AsReadOnly();
    }

    public OneNoteBinaryPayload? ResolveFileData(OneNoteRevisionStoreObject item) {
        return TryResolveFileData(item, out _, out OneNoteBinaryPayload? payload) ? payload : null;
    }

    internal bool TryResolveFileData(OneNoteRevisionStoreObject item, out Guid id, out OneNoteBinaryPayload? payload) {
        id = Guid.Empty;
        payload = null;
        string? reference = item.FileDataReference;
        if (reference != null && reference.StartsWith(OneNoteExternalFiles.ReferencePrefix, StringComparison.OrdinalIgnoreCase)) {
            string name = reference.Substring(OneNoteExternalFiles.ReferencePrefix.Length).Trim().TrimEnd('\0');
            if (!OneNoteExternalFiles.TryParseName(name, out id)) return false;
            payload = _externalFiles?.Invoke(name);
            if (ReferenceEquals(payload, OneNoteExternalFiles.Refused)) {
                payload = null;
                RefusedExternalFiles++;
                return false;
            }
            UnresolvedExternalFiles += payload == null ? 1 : 0;
            return payload != null;
        }
        if (reference == null || !reference.StartsWith("<ifndf>", StringComparison.OrdinalIgnoreCase)) return false;
        string value = reference.Substring(7).Trim().TrimEnd('\0');
        if (!Guid.TryParse(value, out id) || !_fileData.TryGetValue(id, out OneNoteFileDataStoreObject? fileData)) return false;
        payload = fileData.Payload;
        return true;
    }
}

internal sealed class OneNoteMaterializedObjectSpace {
    private readonly Dictionary<OneNoteExtendedGuid, OneNoteRevisionStoreObject> _objects;
    private readonly Dictionary<uint, OneNoteExtendedGuid> _roots;
    private readonly Action<OneNoteExtendedGuid> _markMapped;

    public OneNoteMaterializedObjectSpace(
        OneNoteRevisionManifest revision,
        Dictionary<OneNoteExtendedGuid, OneNoteRevisionStoreObject> objects,
        Dictionary<uint, OneNoteExtendedGuid> roots,
        Action<OneNoteExtendedGuid> markMapped) {
        Revision = revision;
        _objects = objects;
        _roots = roots;
        _markMapped = markMapped;
    }

    public OneNoteRevisionManifest Revision { get; }
    public IEnumerable<OneNoteRevisionStoreObject> Objects => _objects.Values;
    internal IReadOnlyDictionary<uint, OneNoteExtendedGuid> Roots => _roots;

    public OneNoteRevisionStoreObject? GetObject(OneNoteExtendedGuid id) {
        _objects.TryGetValue(id, out OneNoteRevisionStoreObject? value);
        if (value != null && OneNoteSemanticMapper.IsKnownJcid(value.Jcid)) _markMapped(id);
        return value;
    }

    public OneNoteRevisionStoreObject? GetRoot(uint role) {
        return _roots.TryGetValue(role, out OneNoteExtendedGuid? id) ? GetObject(id) : null;
    }
}
