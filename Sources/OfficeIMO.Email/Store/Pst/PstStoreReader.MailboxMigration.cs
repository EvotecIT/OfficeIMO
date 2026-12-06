namespace OfficeIMO.Email.Store;

internal sealed partial class PstStoreReader {
    private HashSet<uint>? _mailboxMigrationFolders;
    private Dictionary<uint, List<uint>>? _mailboxFallbackItems;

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
        if (TryGetRegularContentsTable(folderNid, out ulong dataBid, out ulong subnodeBid)) {
            _mailboxMigrationFolders!.Remove(folderNid);
            _mailboxFallbackItems?.Remove(folderNid);
            foreach (ItemSelection selection in EnumerateTableSelections(dataBid, subnodeBid, folderNid,
                         isAssociated: false).Take(maxItems)) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return CreateItemReference(selection);
            }
            yield break;
        }

        IEnumerable<uint> fallback;
        if (_mailboxFallbackItems == null) {
            fallback = ScanMailboxFallbackItems(folderNid, cancellationToken);
        } else if (_mailboxFallbackItems.TryGetValue(folderNid, out List<uint>? items)) {
            fallback = items;
        } else {
            yield break;
        }

        string folderId = FormatId(folderNid);
        foreach (uint nid in fallback.Take(maxItems)) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return new EmailStoreItemReference(FormatId(nid), folderId, isAssociated: false, isOrphaned: false);
        }
    }

    private IEnumerable<uint> ScanMailboxFallbackItems(uint folderNid, CancellationToken cancellationToken) {
        // Keep only NIDs from the selected folders, bounded by the NDB traversal budget.
        var folders = new Dictionary<uint, List<uint>>();
        foreach (PstNodeReference node in EnumerateNodes()) {
            if (node.Type != 0x04) continue;
            if (_mailboxMigrationFolders!.Contains(node.ParentNid)) {
                if (!folders.TryGetValue(node.ParentNid, out List<uint>? items)) {
                    items = new List<uint>();
                    folders.Add(node.ParentNid, items);
                }
                items.Add(node.Nid);
                if (node.ParentNid == folderNid) yield return node.Nid;
            } else if (!_folderNodes.ContainsKey(node.ParentNid)) {
                AddMissingParentDiagnostic(node);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        // Publish only after a full pass. Disposal after a prefix discards the incomplete index.
        _mailboxFallbackItems = folders;
    }

    private bool TryGetRegularContentsTable(uint folderNid, out ulong dataBid, out ulong subnodeBid) {
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes = Ndb.ReadSubnodes(_folderNodes[folderNid].SubnodeBid,
            _cancellationToken);
        return TryGetTable((folderNid & ~0x1FU) | 0x0EU, subnodes, out dataBid, out subnodeBid);
    }
}
