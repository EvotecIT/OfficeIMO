using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Keeps an upper bound of the completed file size up to date, so that an item or folder that would take the PST
/// past <see cref="OfficeOutputOptions.MaxOutputBytes"/> is refused and taken back while the file is still in bounds.
/// </summary>
internal sealed partial class PstStoreWriterCore {
    // Folder PCs are bounded with every default-folder EntryID the writer can give the Inbox or the root.
    private const int FolderProperties = 13;
    private const int DefaultFolderEntryIds = 6;
    private const int StoreProperties = 20;
    private const int NodesPerFolder = 4;
    // Templates, receive folders, outgoing queue, name map, store, hierarchy map, queues and search criteria.
    private const int StructureNodes = 24;
    private const int EntryIdLength = 24;
    private const int ReplicaIdLength = 16;
    private const int ReplVersionHistoryLength = 24;

    private static readonly Lazy<(int Columns, int RowSize)> HierarchyLayout =
        new Lazy<(int, int)>(() => PstTableContextWriter.MeasureLayout(HierarchyColumns!));
    private static readonly Lazy<(int Columns, int RowSize)> ContentsLayout =
        new Lazy<(int, int)>(() => PstTableContextWriter.MeasureLayout(ContentsColumns!));
    private static readonly Lazy<(int Columns, int RowSize)> AssociatedLayout =
        new Lazy<(int, int)>(() => PstTableContextWriter.MeasureLayout(AssociatedColumns!));
    private static readonly Lazy<PstWriterSpace> FixedStructure = new Lazy<PstWriterSpace>(MeasureFixedStructure);

    private PstWriterSpace _folderSpace;
    private List<EmailStoreDiagnostic>? _pendingDiagnostics;
    private bool _pendingLossDropped;
    private bool _pendingInformationDropped;

    /// <summary>
    /// Upper bound of the file size <see cref="Complete"/> would produce now: the working file plus the folder tables,
    /// property contexts, indexes and allocation maps it still has to write.
    /// </summary>
    internal long ProjectedLength {
        get {
            ThrowIfUnavailable();
            return ProjectLength(pendingNodes: 0);
        }
    }

    private long ProjectLength(int pendingNodes) {
        PstWriterSpace structure = _folderSpace + FixedStructure.Value + MeasureStoreStructure();
        long nodes = checked(_nodes.Count + pendingNodes + (long)_folders.Count * NodesPerFolder + StructureNodes);
        long blocks = checked(_file.BlockCount + structure.Blocks);
        long tail = checked(structure.Bytes + PstWriterSpaceBound.NodeTree(nodes) + PstWriterSpaceBound.BlockTree(blocks));
        return PstWriterSpaceBound.FinalLength(checked(_file.DataEnd + PstWriterSpaceBound.WithReservedPages(tail)));
    }

    private void ThrowIfProjectedOverLimit(int pendingNodes) {
        long projected = ProjectLength(pendingNodes);
        if (projected > _options.MaxOutputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailStorePstWriterOptions.MaxOutputBytes), projected, _options.MaxOutputBytes);
        }
    }

    /// <summary>Writes one item so that a failure, the output limit included, leaves no part of it behind.</summary>
    private uint WriteItemWithinLimit(FolderState folder, bool isAssociated, Func<uint, WrittenMessage> writeMessage,
        out IReadOnlyList<MapiProperty> tableProperties) {
        int nodeCount = _nodes.Count;
        int itemCount = _items.Count;
        long itemPayloadLength = _items.PayloadLength;
        // The projection only grows, so an item can't fit once it is over the limit.
        ThrowIfProjectedOverLimit(pendingNodes: 1);
        uint nextMessageIndex = _nextMessageIndex;
        int namedProperties = _namedProperties.Count;
        PstWriterRollbackPoint point = _file.CaptureRollbackPoint();
        _pendingDiagnostics = new List<EmailStoreDiagnostic>();
        _pendingLossDropped = false;
        _pendingInformationDropped = false;
        PstWriterTableSpace table = isAssociated ? folder.Associated : folder.Contents;
        PstWriterValueSpace row = default;
        bool rowCounted = false;
        try {
            uint itemNid = AllocateNid(ref _nextMessageIndex, isAssociated ? 0x08U : 0x04U);
            WrittenMessage message = writeMessage(itemNid);
            tableProperties = SelectTableProperties(message.TableProperties,
                isAssociated ? AssociatedColumns : ContentsColumns);
            row = PstWriterSpaceBound.TableRow(tableProperties);
            UpdateFolderSpace(folder, () => table.Add(row));
            rowCounted = true;
            ThrowIfProjectedOverLimit(pendingNodes: 1);
            _nodes.Add(new PstWriterNode(itemNid, folder.Nid, message.Context.DataBid, message.Context.SubnodeBid));
            _items.Add(folder.Nid, itemNid, isAssociated, tableProperties);
            _file.ReleaseRollbackPoint();
            List<EmailStoreDiagnostic> diagnostics = _pendingDiagnostics;
            _pendingDiagnostics = null;
            foreach (EmailStoreDiagnostic diagnostic in diagnostics) Report(diagnostic);
            // The pending list was full, so the report is full too once it is replayed.
            if (_pendingInformationDropped) NoteInformationOmitted();
            if (_pendingLossDropped) _diagnosticsTruncated = true;
            return itemNid;
        } catch {
            _pendingDiagnostics = null;
            _pendingLossDropped = false;
            if (rowCounted) UpdateFolderSpace(folder, () => table.Remove(row));
            _items.Truncate(itemCount, itemPayloadLength);
            _nodes.Truncate(nodeCount);
            _file.RollBack(point);
            _namedProperties.Truncate(namedProperties);
            _nextMessageIndex = nextMessageIndex;
            throw;
        }
    }

    private void RegisterFolder(FolderState folder) {
        folder.HierarchyRow = MeasureHierarchyRow(folder);
        if (folder.ParentNid != folder.Nid && _folders.TryGetValue(folder.ParentNid, out FolderState? parent)) {
            UpdateFolderSpace(parent, () => parent.Hierarchy.Add(folder.HierarchyRow));
        }
        folder.Space = MeasureFolder(folder);
        _folderSpace += folder.Space;
    }

    private void UnregisterFolder(FolderState folder) {
        _folderSpace -= folder.Space;
        folder.Space = default;
        if (folder.ParentNid != folder.Nid && _folders.TryGetValue(folder.ParentNid, out FolderState? parent)) {
            UpdateFolderSpace(parent, () => parent.Hierarchy.Remove(folder.HierarchyRow));
        }
    }

    private void UpdateFolderSpace(FolderState folder, Action change) {
        change();
        PstWriterSpace space = MeasureFolder(folder);
        _folderSpace = _folderSpace - folder.Space + space;
        folder.Space = space;
    }

    /// <summary>Recounts the folder tables from the folders and the item spool of a resumed writer.</summary>
    private void RebuildProjection() {
        _folderSpace = default;
        foreach (FolderState folder in _folders.Values) {
            folder.Hierarchy.Clear();
            folder.Contents.Clear();
            folder.Associated.Clear();
            folder.Space = default;
        }
        foreach (FolderState folder in _folders.Values) {
            folder.HierarchyRow = MeasureHierarchyRow(folder);
            if (folder.ParentNid != folder.Nid && _folders.TryGetValue(folder.ParentNid, out FolderState? parent)) {
                parent.Hierarchy.Add(folder.HierarchyRow);
            }
        }
        foreach ((uint folderNid, bool associated, PstWriterTableRow row) in _items.ReadAll()) {
            if (!_folders.TryGetValue(folderNid, out FolderState? folder)) {
                throw new InvalidDataException("The PST item spool contained an unmapped folder row.");
            }
            (associated ? folder.Associated : folder.Contents).Add(PstWriterSpaceBound.TableRow(row.Properties));
        }
        foreach (FolderState folder in _folders.Values) {
            folder.Space = MeasureFolder(folder);
            _folderSpace += folder.Space;
        }
    }

    private static PstWriterValueSpace MeasureHierarchyRow(FolderState folder) =>
        PstWriterSpaceBound.Text(folder.Name) + PstWriterSpaceBound.Text(folder.ContainerClass) +
        PstWriterSpaceBound.Value(ReplicaIdLength) + PstWriterSpaceBound.Value(ReplVersionHistoryLength);

    private static PstWriterSpace MeasureFolder(FolderState folder) {
        PstWriterValueSpace properties = PstWriterSpaceBound.Value(EntryIdLength) +
            PstWriterSpaceBound.Text(folder.Name) + PstWriterSpaceBound.Text(folder.ContainerClass);
        for (int index = 0; index < DefaultFolderEntryIds; index++) properties += PstWriterSpaceBound.Value(EntryIdLength);
        return PstWriterSpaceBound.PropertyContext(FolderProperties, properties) +
            Table(HierarchyLayout.Value, folder.Hierarchy) +
            Table(ContentsLayout.Value, folder.Contents) +
            Table(AssociatedLayout.Value, folder.Associated);
    }

    private static PstWriterSpace Table((int Columns, int RowSize) layout, PstWriterTableSpace rows) =>
        PstWriterSpaceBound.Table(layout.Columns, layout.RowSize, rows.Rows, rows.Values);

    /// <summary>The store, Name-to-ID map and hierarchy map, which grow with the named properties and folders.</summary>
    private PstWriterSpace MeasureStoreStructure() {
        PstWriterValueSpace store = PstWriterSpaceBound.Value(ReplVersionHistoryLength) +
            PstWriterSpaceBound.Value(ReplicaIdLength) + PstWriterSpaceBound.Text(_options.DisplayName) +
            PstWriterSpaceBound.Text(PstWriterProvenance.PropertyValue);
        for (int index = 0; index < 8; index++) store += PstWriterSpaceBound.Value(EntryIdLength);

        // Complete adds the writer provenance name; 256 bytes covers it.
        long entries = _namedProperties.Count + 1L;
        long strings = Math.Max(0, _namedProperties.EncodedLengthBound + 256 - entries * 32);
        PstWriterValueSpace names = PstWriterSpaceBound.Value(entries * 8) +
            PstWriterSpaceBound.Value(entries * 16) + PstWriterSpaceBound.Value(strings) + MeasureNameBuckets(entries * 8);

        return PstWriterSpaceBound.PropertyContext(StoreProperties, store) +
            PstWriterSpaceBound.PropertyContext(4 + 251, names) +
            PstWriterSpaceBound.RecordHeap(_folders.Count, 20, 12, 2);
    }

    /// <summary>Up to 251 hash buckets share <paramref name="bytes"/>; a bucket over 3,580 bytes gets a data tree.</summary>
    private static PstWriterValueSpace MeasureNameBuckets(long bytes) {
        long large = bytes / (PstWriterHeap.MaximumAllocationBytes + 1);
        // A large bucket of b bytes takes at most b * 8192 / 8176 bytes, rounded to whole blocks, plus two blocks.
        var external = new PstWriterSpace(checked(bytes + bytes / 500 + large * 3 * 8192),
            checked(bytes / 8176 + large * 3));
        return new PstWriterValueSpace(bytes, 251, large, external);
    }

    /// <summary>Tables and contexts whose size does not depend on what was written.</summary>
    private static PstWriterSpace MeasureFixedStructure() {
        PstWriterSpace space = default;
        foreach (MapiProperty[] columns in new[] {
            HierarchyColumns, ContentsColumns, AssociatedColumns, SearchContentsColumns, RecipientColumns,
            AttachmentColumns, ChangeHistoryColumns, ReplicationColumns, ChangeTrackingColumns,
            OutgoingQueueColumns, SearchContentsColumns }) {
            (int count, int rowSize) = PstTableContextWriter.MeasureLayout(columns);
            space += PstWriterSpaceBound.Table(count, rowSize, 0, default);
        }
        (int receiveColumns, int receiveRowSize) = PstTableContextWriter.MeasureLayout(ReceiveFolderColumns);
        space += PstWriterSpaceBound.Table(receiveColumns, receiveRowSize, 1, default);
        // Search criteria of the writer-owned search folder, the empty queues and the search activity list.
        space += PstWriterSpaceBound.PropertyContext(1, default);
        space += PstWriterSpaceBound.DataTree(0) + PstWriterSpaceBound.DataTree(4);
        return space;
    }
}
