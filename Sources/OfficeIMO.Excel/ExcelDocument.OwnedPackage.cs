using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private OfficeOpcEditablePackage? _editableWorkbookPackage;
        private ExcelFinishedPackage? _ownedWorkbookSnapshot;
        private bool _ownedWorkbookNeedsPartPreservation;

        private bool _ownedWorkbookRequiresCalculationChainRemoval;

        // A snapshot represents the owner's current edits. It is replaced when the owner changes again.
        private byte[]? _deferredPackageBytes {
            get => GetOwnedWorkbookSnapshot();
            set {
                lock (_deferredOpenGate) {
                    _editableWorkbookPackage?.Dispose();
                    _editableWorkbookPackage = null;
                    _worksheetWithoutCells = null;
                    _recordedCellsSnapshot = null;
                    Volatile.Write(ref _ownedWorkbookSnapshot, value == null ? null : new ExcelFinishedPackage(value));
                }
            }
        }

        /// <summary>
        /// Returns the owned package. <paramref name="forReading"/> accepts the loaded bytes while a read-neutral
        /// content-types correction is still deferred, since every part reads the same before and after it.
        /// </summary>
        private byte[]? GetOwnedWorkbookSnapshot(long? limit = null, bool forReading = false) {
            if (!forReading) ApplyDeferredContentTypes();
            byte[]? snapshot = ReadOwnedSnapshot(limit);
            if (snapshot != null) return snapshot;
            lock (_deferredOpenGate) {
                if (ReadOwnedSnapshot(limit) is { } current) return current;
                if (_editableWorkbookPackage == null) return null;
                int capacity = (int)Math.Min(64 * 1024, limit ?? 64 * 1024);
                using var output = new LimitedMemoryStream(capacity, limit);
                _editableWorkbookPackage.Save(output);
                snapshot = output.ToArray();
                Volatile.Write(ref _ownedWorkbookSnapshot, new ExcelFinishedPackage(snapshot));
                return snapshot;
            }
        }

        // A package still in its save's chunks is refused by its length, before its array is made.
        private byte[]? ReadOwnedSnapshot(long? limit) {
            if (Volatile.Read(ref _ownedWorkbookSnapshot) is { } package) CheckOwnedSnapshotLength(package.Length, limit);
            byte[]? snapshot = ReadPackage(ref _ownedWorkbookSnapshot);
            if (snapshot != null) CheckOwnedSnapshotLength(snapshot.LongLength, limit);
            return snapshot;
        }

        private static void CheckOwnedSnapshotLength(long length, long? limit) {
            if (limit is { } maximum && length > maximum)
                throw CreatePackageMaterializationLimitException($"The Excel package exceeds the {maximum}-byte in-memory limit.");
        }

        // The package reader decodes straight from an exposed buffer instead of copying each packed part first.
        internal static MemoryStream OpenSnapshot(byte[] snapshot) => new MemoryStream(snapshot, 0, snapshot.Length, writable: false, publiclyVisible: true);

        private OfficeOpcEditablePackage GetEditableWorkbookPackage() {
            if (_editableWorkbookPackage != null) return _editableWorkbookPackage;
            // A deferred content-types correction goes into the editable package as its one replaced part, so the
            // unchanged parts are still copied from the loaded bytes when it saves.
            DeferredContentTypes? pending = Volatile.Read(ref _deferredContentTypes);
            byte[] snapshot = ReadPackage(ref _ownedWorkbookSnapshot)!;
            OfficeZipPackageReader? archive = _deferredWorkbook?.Archive;
            if (_deferredWorkbook != null) _deferredWorkbook.Archive = null;
            if (pending == null || !ReferenceEquals(snapshot, pending.Package)) {
                ApplyDeferredContentTypes();
                return _editableWorkbookPackage = OfficeOpcEditablePackage.Open(OpenSnapshot(ReadPackage(ref _ownedWorkbookSnapshot)!), archive);
            }
            OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(OpenSnapshot(snapshot), archive);
            try {
                package.ReplacePart(OfficeOpcEditablePackage.ContentTypesPartName, pending.ContentTypes, pending.ContentTypes.Length);
            } catch {
                package.Dispose();
                throw;
            }
            return _editableWorkbookPackage = package;
        }

        private static OfficeXmlNode ReadPartRoot(OfficeOpcEditablePackage package, string partName) {
            OfficeXmlTree tree = package.GetXml(partName);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static OfficeXmlNode ReadOwnedStylesheet(OfficeOpcEditablePackage package, string workbookPartName) {
            string? partName = package.GetRelatedPartName(workbookPartName, StylesRelationshipType);
            return partName != null && package.PartExists(partName) ? ReadPartRoot(package, partName) : default;
        }

        private bool TryReadOwnedPackage<T>(Func<OfficeOpcEditablePackage, ExcelDeferredWorkbook, T> read, out T value) {
            var (available, result) = Locking.ExecuteRead(EnsureLock(), () => {
                lock (_deferredOpenGate) {
                    ThrowIfDisposed();
                    return _deferredWorkbook is { } workbook
                        ? (true, read(GetEditableWorkbookPackage(), workbook))
                        : (false, default!);
                }
            });
            value = result;
            return available;
        }

        /// <summary>
        /// Projects one owned worksheet while its part is protected by the package gate. A read that never looks at cells
        /// passes <paramref name="readsCells"/> false and gets the worksheet without its <c>sheetData</c> rows.
        /// </summary>
        internal bool TryReadOwnedWorksheet<T>(ExcelDeferredSheet? entry, Func<OfficeXmlNode, T> read, out T value, bool readsCells = true) {
            if (entry == null) {
                value = default!;
                return false;
            }
            return TryReadOwnedPackage((package, workbook) => {
                if (!workbook.Sheets.Contains(entry))
                    throw new InvalidOperationException("The worksheet is no longer part of the workbook.");
                return read(readsCells ? ReadPartRoot(package, entry.PartName) : ReadWorksheetRootWithoutCells(package, entry.PartName));
            }, out value);
        }

        private WorksheetWithoutCells? _worksheetWithoutCells;

        /// <summary>
        /// The worksheet's elements other than its rows. While the package has not parsed or replaced the part, the rows
        /// are cut out of the stored bytes before a tree is built, so reading page, print or header settings of a large
        /// sheet does not build a tree for every cell. The result is kept until the part's content changes.
        /// </summary>
        private OfficeXmlNode ReadWorksheetRootWithoutCells(OfficeOpcEditablePackage package, string partName) {
            object? state = package.GetPartContentState(partName, out int version);
            if (state is OfficeXmlTree parsed) {
                _worksheetWithoutCells = null;
                return new OfficeXmlNode(parsed, parsed.Root);
            }
            WorksheetWithoutCells? cached = _worksheetWithoutCells;
            if (cached != null && ReferenceEquals(cached.Package, package) && ReferenceEquals(cached.State, state) &&
                cached.Version == version && string.Equals(cached.PartName, partName, StringComparison.Ordinal)) return cached.Root;

            if (!package.TryReadUnparsed(partName, out OfficeXmlPullReader reader, out OfficePooledBytes content, processMarkupCompatibility: false))
                return ReadPartRoot(package, partName);
            byte[]? withoutRows = null;
            using (content) {
                if (!reader.Transcoded && TryFindRowsMarkup(reader, out int start, out int end)) {
                    withoutRows = new byte[content.Length - (end - start)];
                    Buffer.BlockCopy(content.Array, 0, withoutRows, 0, start);
                    Buffer.BlockCopy(content.Array, end, withoutRows, start, content.Length - end);
                }
            }
            // With no rows to leave out, the package's own tree serves this read and any later edit.
            if (withoutRows == null) return ReadPartRoot(package, partName);
            OfficeXmlTree tree = OfficeXmlTree.Parse(withoutRows, withoutRows.Length, package.Namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            _worksheetWithoutCells = new WorksheetWithoutCells(package, partName, state, version, root);
            return root;
        }

        /// <summary>Finds the bytes between the <c>sheetData</c> start and end tags of a worksheet, when it has any.</summary>
        private static bool TryFindRowsMarkup(OfficeXmlPullReader reader, out int start, out int end) {
            start = end = 0;
            while (reader.Read() && reader.NodeKind != OfficeXmlNodeKind.StartElement) { }
            if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "worksheet") || reader.IsEmptyElement) return false;
            int worksheetDepth = reader.Depth;
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == worksheetDepth) return false;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != worksheetDepth + 1) continue;
                if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "sheetData")) {
                    if (!reader.IsEmptyElement) reader.SkipElement();
                    continue;
                }
                if (reader.IsEmptyElement) return false;
                start = reader.MarkupEnd;
                int rowsDepth = reader.Depth;
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == rowsDepth) {
                        end = reader.MarkupStart;
                        return true;
                    }
                }
                return false;
            }
            return false;
        }

        private sealed class WorksheetWithoutCells {
            internal WorksheetWithoutCells(OfficeOpcEditablePackage package, string partName, object? state, int version, OfficeXmlNode root) {
                Package = package; PartName = partName; State = state; Version = version; Root = root;
            }
            internal OfficeOpcEditablePackage Package { get; }
            internal string PartName { get; }
            internal object? State { get; }
            internal int Version { get; }
            internal OfficeXmlNode Root { get; }
        }

        internal T ReadWorkbookMarkup<T>(Func<OfficeXmlNode, T> read) {
            if (TryReadOwnedPackage((package, workbook) => read(ReadPartRoot(package, workbook.WorkbookPartName)), out T owned))
                return owned;
            return Locking.ExecuteRead(EnsureLock(), () => read(ExcelPartRef.Workbook(this).Root));
        }

        private void EditWorkbookMarkup(Func<OfficeXmlNode, bool> edit, bool preserveCalculationChain = false) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                if (IsPackageDeferred) {
                    TryEditOwnedPackage((package, workbookPartName) => edit(ReadPartRoot(package, workbookPartName)), preserveCalculationChain: preserveCalculationChain);
                    return;
                }

                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                if (!edit(workbookPart.Root)) return;
                workbookPart.SaveRoot();
                MarkPackageDirty();
            });
        }

        /// <summary>
        /// Edits the deferred workbook's own package under the document lock. A decline or exception
        /// leaves the previous snapshot in place. The callback receives the workbook part name. Part and tree
        /// handles are valid only during the callback.
        /// </summary>
        internal bool TryEditOwnedPackage(Func<OfficeOpcEditablePackage, string, bool> edit,
            bool canRewriteAsTabular = false, bool corePropertiesOnly = false, bool preserveCalculationChain = false) {
            ArgumentNullException.ThrowIfNull(edit);
            ThrowIfDisposed();
            if (!IsPackageDeferred) return false;
            return Locking.ExecuteWrite(EnsureLock(), () => WithDeferredOpenGate(() => {
                ThrowIfDisposed();
                if (_deferredWorkbook is not { } workbook) return false;
                if (_deferredReadOnly) throw new IOException("Cannot edit a read-only workbook package.");
                OfficeOpcEditablePackage package = GetEditableWorkbookPackage();
                using OfficeOpcEditablePackage.Edit transaction = package.BeginEdit();
                if (!edit(package, workbook.WorkbookPartName)) return false;
                transaction.Commit();

                Volatile.Write(ref _ownedWorkbookSnapshot, null);
                _recordedCellsSnapshot = null;
                _deferredPackageWrittenHere = true;
                _ownedWorkbookNeedsPartPreservation |= !canRewriteAsTabular;
                _ownedWorkbookRequiresCalculationChainRemoval |= !corePropertiesOnly && !preserveCalculationChain;
                _packagePropertiesDirty |= corePropertiesOnly;
                _deferredHasCellMetadata = null;
                _xmlFormulaWorkbook = null;
                foreach (ExcelDeferredSheet sheet in workbook.Sheets) {
                    sheet.TableHeadersRead = false;
                    sheet.FormulaModel = null;
                }
                ForgetDeferredTables();
                ReleaseReadSnapshot();
                MarkPackageDirty();
                return true;
            }));
        }
    }
}
