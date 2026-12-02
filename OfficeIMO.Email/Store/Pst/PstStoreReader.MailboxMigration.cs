namespace OfficeIMO.Email.Store;

internal sealed partial class PstStoreReader {
    private HashSet<uint>? _mailboxMigrationFolders;
    private Dictionary<uint, List<uint>?>? _mailboxFallbackItems;

    internal void SetMailboxMigrationFolders(IEnumerable<EmailStoreFolderId> folders, CancellationToken cancellationToken) {
        var selectedFolders = new HashSet<uint>();
        foreach (EmailStoreFolderId folder in folders) {
            cancellationToken.ThrowIfCancellationRequested();
            uint nid = ParseId(folder.Value);
            if (!_folderNodes.ContainsKey(nid)) {
                throw new KeyNotFoundException("The requested folder does not belong to this PST/OST session.");
            }
            selectedFolders.Add(nid);
        }
        _mailboxMigrationFolders = selectedFolders;
        _mailboxFallbackItems = null;
    }

    private IEnumerable<EmailStoreItemReference> EnumerateMailboxMigrationFolder(uint folderNid, int maxItems,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_mailboxFallbackItems == null || !_mailboxFallbackItems.TryGetValue(folderNid, out List<uint>? fallback)) {
            if (TryGetRegularContentsTable(folderNid, out ulong dataBid, out ulong subnodeBid)) {
                foreach (ItemSelection selection in EnumerateTableSelections(dataBid, subnodeBid, folderNid,
                             isAssociated: false).Take(maxItems)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    yield return CreateItemReference(selection);
                }
                yield break;
            }

            _mailboxFallbackItems ??= IndexMailboxFallbackItems(folderNid, cancellationToken);
            fallback = _mailboxFallbackItems[folderNid];
        }

        if (fallback == null) yield break;
        string folderId = FormatId(folderNid);
        int count = Math.Min(fallback.Count, maxItems);
        for (int index = 0; index < count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return new EmailStoreItemReference(FormatId(fallback[index]), folderId,
                isAssociated: false, isOrphaned: false);
        }
    }

    private Dictionary<uint, List<uint>?> IndexMailboxFallbackItems(uint firstFallbackFolder,
        CancellationToken cancellationToken) {
        var folders = new Dictionary<uint, List<uint>?> { [firstFallbackFolder] = null };
        foreach (uint folderNid in _mailboxMigrationFolders!) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folderNid == firstFallbackFolder) continue;
            try {
                if (!TryGetRegularContentsTable(folderNid, out _, out _)) folders.Add(folderNid, null);
            } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException or NotSupportedException) {
                // Leave unreadable table metadata to normal enumeration if migration reaches this folder.
            }
        }

        // Retain compact NIDs only for selected folders without a table. The NDB traversal budget bounds the index.
        foreach (PstNodeReference node in EnumerateNodes()) {
            if (node.Type != 0x04) continue;
            if (folders.TryGetValue(node.ParentNid, out List<uint>? items)) {
                if (items == null) folders[node.ParentNid] = items = new List<uint>();
                items.Add(node.Nid);
            } else if (!_folderNodes.ContainsKey(node.ParentNid)) {
                AddMissingParentDiagnostic(node);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return folders;
    }

    private bool TryGetRegularContentsTable(uint folderNid, out ulong dataBid, out ulong subnodeBid) {
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes = Ndb.ReadSubnodes(_folderNodes[folderNid].SubnodeBid,
            _cancellationToken);
        return TryGetTable((folderNid & ~0x1FU) | 0x0EU, subnodes, out dataBid, out subnodeBid);
    }
}
