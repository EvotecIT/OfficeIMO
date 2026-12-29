using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Saving a workbook whose package was never opened writes the loaded package again through OfficeIMO's own
    /// Open XML layer: parts nothing changed are copied as stored, edited worksheets are merged with their new values,
    /// the shared strings and styles gain what the values need, and docProps/core.xml gets the modification time a
    /// save through the model gives it. Anything this path does not cover opens the package and saves as before.
    /// </summary>
    /// <remarks>
    /// The model's save can also run a whole-workbook preflight that repairs damaged references and adds default views
    /// to every worksheet, when workbook state asks for it or <see cref="ExcelSaveOptions.SafePreflight"/> is set. This
    /// path leaves parts it did not edit as they were read, as Excel does; <see cref="ExcelSaveOptions.SafePreflight"/>
    /// and the other repair options send the save through the model.
    /// </remarks>
    public partial class ExcelDocument {
        private const string SharedStringsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sharedStrings";
        private const string StylesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "styles";
        private const string TableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "table";

        private readonly object _deferredEditsGate = new();
        // Sheets with recorded changes, in the order their first change was made.
        private readonly List<ExcelSheet> _deferredEditedSheets = new();
        private long _deferredEditsVersion;
        private (long Version, byte[] Bytes)? _recordedCellsSnapshot;
        private const string CellMetadataRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sheetMetadata";
        private bool? _deferredHasCellMetadata;

        /// <summary>Records a plain value for the owned save; false when the sheet needs the model for it.</summary>
        // Runs for every recorded cell, so it is compiled optimized from the first call rather than tiered up.
#if NETCOREAPP3_0_OR_GREATER
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
#endif
        internal bool RecordDeferredCellEdit(ExcelSheet sheet, in ExcelDeferredCellEdit edit) {
            ExcelDeferredSheet? entry = sheet.DeferredEntry;
            ExcelDeferredWorkbook? workbook = _deferredWorkbook;
            if (entry == null || workbook == null) return false;
            if (edit.Kind != ExcelDeferredCellKind.Style && !entry.IsNewSheet) {
                if (IsTableHeaderCell(entry, edit.Row, edit.Column)) {
                    // Text renames the column, which the owned path applies unless formulas or fields follow the name.
                    if (edit.Kind == ExcelDeferredCellKind.Text && TryRecordDeferredTableHeader(sheet, entry, edit)) return true;
                    OpenDeferredPackage("Cell value in a table header row on worksheet '" + entry.Name + "'");
                    return false;
                }
                if (WorkbookHasCellMetadata(workbook)) {
                    OpenDeferredPackage("Cell value in a workbook with cell metadata (dynamic arrays or rich values)");
                    return false;
                }
            }
            lock (_deferredEditsGate) {
                // The package may have opened since the relationship checks.
                if (_deferredWorkbook == null || !ReferenceEquals(sheet.DeferredEntry, entry)) return false;
                ExcelDeferredCellStore? store = entry.Cells;
                if (store == null) {
                    // A workbook with one new sheet is eligible for the compact row writer. Other edits use
                    // the same recorded-cell merge that updates existing worksheet parts.
                    bool tabular = entry.IsNewSheet && _deferredEditedSheets.Count == 0 && edit.Kind != ExcelDeferredCellKind.Style;
                    entry.Cells = store = TrackPooledCells(new ExcelDeferredCellStore(tabular));
                    _deferredEditedSheets.Add(sheet);
                }
                store.Add(edit);
                _deferredEditsVersion++;
            }
            if (!_packageDirty) MarkPackageDirty();
            MarkFormulaInputMutation();
            return true;
        }

        // A value written to a table's header row renames its column, which the model does; the header rows of the
        // sheet's tables are read once.
        private bool IsTableHeaderCell(ExcelDeferredSheet entry, int row, int column) {
            if (!entry.TableHeadersRead) {
                lock (_deferredOpenGate) {
                    if (_deferredWorkbook == null) return false;
                    if (!entry.TableHeadersRead) {
                        entry.TableHeaders = ReadTableHeaders(entry, GetEditableWorkbookPackage());
                        entry.TableHeadersRead = true;
                    }
                }
            }
            List<(int Row, int First, int Last)>? headers = entry.TableHeaders;
            // A table the owned reader cannot read counts as covering every cell.
            if (headers == null) return true;
            foreach ((int headerRow, int first, int last) in headers) {
                if (row == headerRow && column >= first && column <= last) return true;
            }
            return false;
        }

        private static List<(int Row, int First, int Last)>? ReadTableHeaders(ExcelDeferredSheet entry, OfficeOpcEditablePackage package) {
            var headers = new List<(int Row, int First, int Last)>();
            try {
                string relationshipPart = OfficeOpcPartNames.GetRelationshipsPartName(entry.PartName);
                if (!package.PartExists(relationshipPart)) return headers;

                OfficeXmlNode relationships = ReadPartRoot(package, relationshipPart);
                foreach (OfficeXmlNode relationship in relationships.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    string? type = relationship.Attribute("Type");
                    if (type == null || OfficeXmlNamespaces.NormalizeRelationshipType(type) != TableRelationshipType) continue;
                    string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipPart, relationship.Attribute("Target"));
                    if (string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)
                        || target == null || !package.PartExists(target)) return null;

                    OfficeXmlNode table = ReadPartRoot(package, target);
                    if (!table.Is(OfficeXmlNamespaces.SpreadsheetML, "table")) return null;
                    if (table.Attribute("headerRowCount") == "0") continue;
                    if (table.Attribute("ref") is not { } reference
                        || !ExcelA1.TryParseRange(reference, out int top, out int left, out _, out int right)) return null;
                    headers.Add((top, left, right));
                }
                return headers;
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                return null;
            }
        }

        // Dynamic arrays and rich values live in the workbook's cell metadata part.
        private bool WorkbookHasCellMetadata(ExcelDeferredWorkbook workbook) {
            if (_deferredHasCellMetadata is { } known) return known;
            lock (_deferredOpenGate) {
                if (_deferredWorkbook == null) return false;
                if (_deferredHasCellMetadata is { } cached) return cached;
                bool found = true;
                try {
                    found = GetEditableWorkbookPackage().GetRelatedPartName(workbook.WorkbookPartName, CellMetadataRelationshipType) != null;
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                    // If the metadata relationships are unreadable, treat the cell as potentially rich.
                }
                _deferredHasCellMetadata = found;
                return found;
            }
        }

        // Answers from the part list, so that calculating a workbook without charts leaves its package unopened.
        private bool LoadedPackageHasNoCharts() {
            if (!IsPackageDeferred) return false;
            lock (_deferredOpenGate) {
                if (_deferredWorkbook == null) return false;
                try {
                    return !GetEditableWorkbookPackage().DeclaresContentType(ExcelPackagePartTypes.Get(ExcelPartKind.Chart).ContentType!);
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                    return false;
                }
            }
        }

        /// <summary>Writes the recorded values through the model once the package is open, in their original order.</summary>
        private void ReplayDeferredCellEdits() {
            ExcelSheet[] sheets;
            lock (_deferredEditsGate) {
                sheets = _deferredEditedSheets.ToArray();
                _deferredEditedSheets.Clear();
            }
            // Every handle to a sheet is bound by now; the one that recorded first applies the sheet's changes. A sheet
            // whose changes fail does not stop the others from being applied; the first failure is raised after them.
            System.Runtime.ExceptionServices.ExceptionDispatchInfo? failure = null;
            _replayedCellStyles = new ReplayedCellStyles();
            try {
                foreach (ExcelSheet sheet in sheets) {
                    ExcelDeferredCellStore? store = sheet.DeferredCellsForReplay;
                    sheet.DeferredCellsForReplay = null;
                    if (store == null) continue;
                    try {
                        sheet.ReplayDeferredCells(store);
                    } catch (Exception exception) {
                        failure ??= System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception);
                    }
                }
            } finally {
                _replayedCellStyles = null;
            }
            failure?.Throw();
        }

        // Replay applies the same few style changes to every recorded cell. The package is open under the write lock and
        // no caller code runs, so the styles part cannot be replaced meanwhile, and a style the stylesheet derived keeps
        // its index: each change is looked up once here instead of finding the styles part again for every cell. Changes are
        // keyed as the stylesheet keys its derivations, so equal changes share one entry even when they are separate instances.
        private ReplayedCellStyles? _replayedCellStyles;

        private sealed class ReplayedCellStyles {
            internal readonly int Thread = Environment.CurrentManagedThreadId;
            internal readonly Dictionary<(uint Style, ExcelStyleOperation.StyleKey Operation), uint> Derived = new();
        }

        /// <summary>Takes the recorded changes for a save; changes recorded while it runs start new stores.</summary>
        private (ExcelSheet Sheet, ExcelDeferredCellStore Store)[] TakeDeferredEdits() {
            lock (_deferredEditsGate) {
                var taken = new (ExcelSheet Sheet, ExcelDeferredCellStore Store)[_deferredEditedSheets.Count];
                for (int index = 0; index < taken.Length; index++) {
                    ExcelSheet sheet = _deferredEditedSheets[index];
                    ExcelDeferredSheet entry = sheet.DeferredEntry ?? throw new InvalidOperationException("A recorded worksheet is bound to the model.");
                    taken[index] = (sheet, entry.Cells!);
                    entry.Cells = null;
                }
                _deferredEditedSheets.Clear();
                return taken;
            }
        }

        /// <summary>
        /// Reads and edits through the model see recorded changes once the model has replayed them, so it opens before they
        /// look for unsaved cells or move buffered ones into the worksheet: the replay can leave values in the cell buffer.
        /// </summary>
        internal void OpenDeferredPackageBeforeReadingRecordedChanges() {
            if (_deferredWorkbook == null) return;
            if (HasRecordedDeferredCellEdits()) OpenDeferredPackage("Read after recorded changes");
        }

        private bool HasRecordedDeferredCellEdits() {
            lock (_deferredEditsGate) return _deferredEditedSheets.Count > 0;
        }

        /// <summary>
        /// A binary save opens the package before the writers read recorded edits. An XLSB imported into the owned package
        /// can copy its untouched source first. A rewrite opens the package when the XLSB writer needs those edits.
        /// </summary>
        private void OpenDeferredPackageForBinaryTarget(bool binaryTarget, bool nativeXlsbTarget) {
            if (binaryTarget && _deferredWorkbook != null && !(nativeXlsbTarget && _xlsbDeferredBaseline != null)) {
                OpenDeferredPackage("Save: the target is a binary workbook");
            }
        }

        private static bool IsBinaryWorkbookPath(string path) =>
            ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)
            || string.Equals(Path.GetExtension(path), ".xlsb", StringComparison.OrdinalIgnoreCase);

        /// <summary>Puts back changes a save did not write, ahead of any recorded while it ran.</summary>
        private void RestoreDeferredEdits((ExcelSheet Sheet, ExcelDeferredCellStore Store)[] taken) {
            if (taken.Length == 0) return;
            List<(ExcelSheet Sheet, ExcelDeferredCellStore Store)>? bound = null;
            lock (_deferredEditsGate) {
                var later = new List<ExcelSheet>(_deferredEditedSheets);
                _deferredEditedSheets.Clear();
                foreach ((ExcelSheet sheet, ExcelDeferredCellStore store) in taken) {
                    if (sheet.DeferredEntry is not { } entry) {
                        // The package opened meanwhile; these changes go through the model below.
                        (bound ??= new()).Add((sheet, store));
                        continue;
                    }
                    if (entry.Cells is { } newer) {
                        for (int index = 0; index < newer.Count; index++) store.Add(newer[index]);
                    }
                    entry.Cells = store;
                    _deferredEditedSheets.Add(sheet);
                }
                foreach (ExcelSheet sheet in later) {
                    if (!_deferredEditedSheets.Contains(sheet)) _deferredEditedSheets.Add(sheet);
                }
            }
            if (bound != null) {
                foreach ((ExcelSheet sheet, ExcelDeferredCellStore store) in bound) sheet.ReplayDeferredCells(store);
            }
        }

        private bool CanSaveDeferredPackage(ExcelSaveOptions? options) =>
            _deferredWorkbook != null
            && (!_customDocumentPropertiesDirty || SourceFormat == ExcelFileFormat.Xlsx)
            && !HasCalculationSaveWork(options)
            && (options == null || !options.ValidatePackage && !options.SafeRepairDefinedNames && !options.SafePreflight
                && options.FastPackageWriter && options.Format == ExcelFileFormat.Xlsx);

        /// <summary>
        /// Builds the saved package under the workbook gate. A regular save adopts the result before writing to the
        /// destination. A copy keeps the original package and restores any changes taken to build the copy. The caller
        /// holds the package it gets and ends the hold after writing it.
        /// </summary>
        private bool TryPrepareDeferredSave(ExcelSaveOptions? options, string? path, CancellationToken cancellationToken,
            out ExcelFinishedPackage package, out int save, bool copy = false) {
            ExcelFinishedPackage? built = null;
            int completedSave = 0;
            string? declined = null;
            bool prepared = WithDeferredOpenGate(() => {
                if (!CanSaveDeferredPackage(options)) {
                    // Later save preparation can read the package. Enforce the same bound when forming its snapshot.
                    if (_deferredWorkbook != null) GetOwnedWorkbookSnapshot(GetPackageMaterializationLimit(options));
                    return false;
                }
                string? updatedContentType = null;
                if (path != null) {
                    if (CreatedDocumentTypeOf(path) is not { } target
                        || !TryReadDeferredDocumentType(out ExcelDocumentType current, out bool macros)) return false;
                    if (copy) {
                        bool macroEnabled = current is ExcelDocumentType.MacroEnabledWorkbook or ExcelDocumentType.MacroEnabledTemplate;
                        EnsureMacroCompatibleCopy(macros || macroEnabled, path);
                    } else {
                        EnsureVbaCompatibleDocumentType(current, target, macros);
                    }
                    if (current != target) updatedContentType = CreatedMainContentType(target);
                }
                cancellationToken.ThrowIfCancellationRequested();
                if (copy && updatedContentType == null && !HasPendingOwnedCustomProperties && CanUseUnchangedPackageFastPath(options)
                    && !HasRecordedDeferredCellEdits()) {
                    ThrowIfPackageMaterializationExceedsLimit(_unchangedPackage!.Length, options);
                    built = HoldPackage(ref _unchangedPackageValue);
                    return built != null;
                }

                var taken = TakeDeferredEdits();
                bool completed = false;
                try {
                    // The package is built within the in-memory limit; past it the save throws before anything is written.
                    long? limit = GetPackageMaterializationLimit(options);
                    // A new workbook's single sheet of plain values saves through the tabular writer its cell buffer uses.
                    bool tabular = updatedContentType == null && !_customDocumentPropertiesDirty
                        && TryCreateTabularPackageBytes(taken, limit, out built)
                        && (copy || TryRebindDeferredSheets(built!));
                    if (!tabular) {
                        DiscardFinishedPackage(ref built);
                        var edits = copy ? CopyTabularEdits(taken) : taken;
                        if (!TryCreateDeferredPackageBytes(edits, limit, updatedContentType, out built, out string? reason, commitToOwner: !copy, options)) {
                            declined = reason ?? "the owned save declined";
                            return false;
                        }
                    }
                    if (copy) {
                        // Only the caller's hold keeps a copy.
                        built!.Release();
                        return true;
                    }
                    if (_customDocumentPropertiesDirty) CompleteCustomPropertiesSave();
                    completedSave = CompleteDeferredSave(built!, keepEditablePackage: !tabular);
                    _deferredSaveDiagnostics = tabular ? ExcelSaveDiagnostics.DirectDataSetPackage() : ExcelSaveDiagnostics.OwnedPackage();
                    completed = true;
                    return true;
                } finally {
                    if (!completed) RestoreDeferredEdits(taken);
                }
            });
            package = built!;
            save = completedSave;
            // The package opens outside the gate, taking the document lock first as every opener does.
            if (declined != null) OpenDeferredPackage("Save: " + declined);
            return prepared;
        }

        // The merge indexes cell edits, which converts a tabular store to ordinary records. Copying must leave the
        // writer's live tabular buffer available for the next cell it writes.
        private static (ExcelSheet Sheet, ExcelDeferredCellStore Store)[] CopyTabularEdits(
            (ExcelSheet Sheet, ExcelDeferredCellStore Store)[] edits) {
            (ExcelSheet Sheet, ExcelDeferredCellStore Store)[]? copy = null;
            for (int index = 0; index < edits.Length; index++) {
                (ExcelSheet sheet, ExcelDeferredCellStore source) = edits[index];
                if (source.Tabular is not { } buffer) continue;

                var stored = new ExcelDeferredCellStore { HeaderTables = source.HeaderTables };
                foreach ((int row, int column, object? value) in buffer.EnumerateWrittenCells()) {
                    ExcelDeferredCellEdit edit = value switch {
                        string text => new() { Kind = ExcelDeferredCellKind.Text, Payload = text },
                        double number => new() { Kind = ExcelDeferredCellKind.Number, Number = number },
                        int integer => new() { Kind = ExcelDeferredCellKind.Integer, Number = integer },
                        long integer => new() { Kind = ExcelDeferredCellKind.Integer, Number = integer },
                        decimal number => new() { Kind = ExcelDeferredCellKind.Decimal, Payload = number.ToString(CultureInfo.InvariantCulture) },
                        bool flag => new() { Kind = ExcelDeferredCellKind.Boolean, Number = flag ? 1D : 0D },
                        DateTime date => new() { Kind = ExcelDeferredCellKind.Date, Number = BitConverter.Int64BitsToDouble(date.ToBinary()) },
                        _ => throw new InvalidOperationException("A recorded tabular cell has an unsupported value.")
                    };
                    edit.Row = row;
                    edit.Column = checked((ushort)column);
                    stored.Add(edit);
                }
                copy ??= ((ExcelSheet Sheet, ExcelDeferredCellStore Store)[])edits.Clone();
                copy[index] = (sheet, stored);
            }
            return copy ?? edits;
        }

        /// <summary>Saves through the owned path into a stream, or returns false having written nothing.</summary>
        private bool TryWriteDeferredPackageToStream(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!TryPrepareDeferredSave(options, null, cancellationToken, out ExcelFinishedPackage package, out int save)) return false;
            try {
                WriteFinishedPackage(destination, package, options, cancellationToken);
            } catch {
                // The document holds the saved state; the destination does not, so the next save writes it again.
                MarkPackageDirty();
                throw;
            } finally {
                package.EndHold();
            }
            PublishDeferredSaveDiagnostics(save);
            return true;
        }

        /// <summary>Saves through the owned path into a stream with asynchronous writes, or returns false having written nothing.</summary>
        private async Task<bool> TryWriteDeferredPackageToStreamAsync(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!TryPrepareDeferredSave(options, null, cancellationToken, out ExcelFinishedPackage package, out int save)) return false;
            try {
                await WriteFinishedPackageAsync(destination, package, options, cancellationToken).ConfigureAwait(false);
            } catch {
                MarkPackageDirty();
                throw;
            } finally {
                package.EndHold();
            }
            PublishDeferredSaveDiagnostics(save);
            return true;
        }

        /// <summary>Saves through the owned path using the package type selected by the file extension.</summary>
        private bool TryWriteDeferredPackageToFile(string path, ExcelSaveOptions? options, CancellationToken cancellationToken = default) {
            if (!TryPrepareDeferredSave(options, path, cancellationToken, out ExcelFinishedPackage package, out int save)) return false;
            try {
                CommitPreparedPackageToFile(path, package, options, cancellationToken);
            } catch {
                MarkPackageDirty();
                throw;
            } finally {
                package.EndHold();
            }
            FilePath = path;
            PublishDeferredSaveDiagnostics(save);
            return true;
        }

        private string? ReadDeferredMainContentType() {
            TryReadOwnedPackage((package, workbook) => {
                string? contentType = package.GetContentType(workbook.WorkbookPartName);
                return WorkbookMainContentTypes.FirstOrDefault(type => string.Equals(type, contentType, StringComparison.OrdinalIgnoreCase));
            }, out string? type);
            return type;
        }

        /// <summary>Reports the owned save once its destination holds the package, unless another save reported meanwhile.</summary>
        private void PublishDeferredSaveDiagnostics(int save) {
            if (Interlocked.CompareExchange(ref _saveDiagnosticsVersion, 0, 0) == save) LastSaveDiagnostics = _deferredSaveDiagnostics;
        }

        // The writer the last prepared owned save used, reported once the destination holds its package.
        private ExcelSaveDiagnostics _deferredSaveDiagnostics = ExcelSaveDiagnostics.OwnedPackage();

        /// <summary>
        /// The document now holds what it saved: later reads and saves start from this package. Returns the diagnostics version to report against
        /// for <see cref="PublishDeferredSaveDiagnostics"/>.
        /// </summary>
        private int CompleteDeferredSave(ExcelFinishedPackage package, bool keepEditablePackage = false) {
            TrackPooledCells(package);
            // A native edit has already committed to the editable owner. The tabular writer supplies a new package.
            if (!keepEditablePackage) _deferredPackageBytes = null;
            Volatile.Write(ref _ownedWorkbookSnapshot, package);
            if (_deferredWorkbook != null) _deferredWorkbook.Archive = null;
            _deferredPackageWrittenHere = true;
            _ownedWorkbookRequiresCalculationChainRemoval = false;
            _recordedCellsSnapshot = null;
            foreach (ExcelDeferredSheet entry in _deferredWorkbook?.Sheets ?? new List<ExcelDeferredSheet>()) {
                entry.TableHeadersRead = false;
                entry.IsNewSheet = false;
                // Formula models read the replaced bytes; the next formula read reads the saved ones.
                entry.FormulaModel = null;
            }
            _xmlFormulaWorkbook = null;
            ForgetDeferredTables();
            _deferredHasCellMetadata = null;
            AdoptPackage(package);
            bool pending;
            lock (_deferredEditsGate) pending = _deferredEditedSheets.Count > 0;
            // Changes recorded while the save ran are still to be saved.
            if (pending) MarkPackageDirty();
            ReleaseReadSnapshot();
            return Interlocked.CompareExchange(ref _saveDiagnosticsVersion, 0, 0);
        }

        /// <summary>Gives back a package that was built and is not used.</summary>
        private static void DiscardFinishedPackage(ref ExcelFinishedPackage? package) {
            if (package == null) return;
            package.Release();
            package.EndHold();
            package = null;
        }

        /// <summary>The array of a package built only to be read, whose chunks are not needed afterwards.</summary>
        private static byte[] TakeBytes(ExcelFinishedPackage package) {
            try {
                return package.GetHeldBytes();
            } finally {
                package.Release();
                package.EndHold();
            }
        }

        /// <summary>Builds the saved package, or returns false when something needs the model.</summary>
        private bool TryCreateDeferredPackageBytes((ExcelSheet Sheet, ExcelDeferredCellStore Store)[] edits, long? limit,
            string? updatedContentType, out ExcelFinishedPackage? package, out string? reason, bool commitToOwner, ExcelSaveOptions? options) {
            _deferredSaveDeclineReason = null;
            bool created = TryCreateDeferredPackageBytesCore(edits, limit, out package, updatedContentType, commitToOwner, options: options);
            reason = _deferredSaveDeclineReason;
            return created;
        }

        private string? _deferredSaveDeclineReason;

        private bool Decline(string reason) {
            _deferredSaveDeclineReason = reason;
            return false;
        }

        private bool TryCreateDeferredPackageBytesCore((ExcelSheet Sheet, ExcelDeferredCellStore Store)[] edits, long? limit,
            out ExcelFinishedPackage? package, string? updatedContentType = null, bool commitToOwner = false, bool forReading = false,
            bool includePendingCustomProperties = false, ExcelSaveOptions? options = null) {
            package = null;
            ExcelDeferredWorkbook workbook = _deferredWorkbook!;

            try {
                OfficeOpcEditablePackage editable = GetEditableWorkbookPackage();
                using OfficeOpcEditablePackage.Edit transaction = editable.BeginEdit();
                if (updatedContentType != null) editable.SetOverride(workbook.WorkbookPartName, updatedContentType);
                string? corePart = editable.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType);
                bool applicationPropertiesRelated = editable.GetRelatedPartName(null, ApplicationPropertiesRelationshipType) != null;
                // The model's save sets the modification time in the core properties, which it creates when missing.
                if (corePart != null && !editable.PartExists(corePart)) return Decline("the core properties relationship has no part");
                if (corePart == null && editable.PartExists(NewCorePropertiesPartName)) return Decline("the core properties part is not related to the package");

                if (!TryApplyOwnedCellEdits(editable, workbook, edits, out long changedBytes)) return false;

                if (!forReading && (_ownedWorkbookRequiresCalculationChainRemoval || edits.Length != 0 || updatedContentType != null)) {
                    RemoveCalculationChain(editable, workbook.WorkbookPartName);
                }
                if (!forReading && _deferredCreated) CreateApplicationPropertiesIfMissing(editable, applicationPropertiesRelated);
                if (SourceFormat == ExcelFileFormat.Xlsx && (!forReading || includePendingCustomProperties)) WriteOwnedCustomProperties(editable);
                if (!forReading) {
                    if (corePart == null) {
                        CreateCoreProperties(editable);
                    } else {
                        SetOwnedCoreProperty(editable.GetXml(corePart), OfficeXmlNamespaces.DublinCoreTerms, "modified", ModifiedTimeText());
                    }
                }

                // Deflated XML is a fraction of its size; the package rarely outgrows its source by more than its new parts.
                // An edit drops the snapshot, and the package the document last matched is about as large.
                long capacity = Math.Min(int.MaxValue / 2, ((_ownedWorkbookSnapshot ?? _packageBaselineValue)?.Length ?? 0) + changedBytes / 3 + 16 * 1024);
                var output = new LimitedMemoryStream((int)Math.Min(capacity, limit ?? capacity), limit);
                try {
                    editable.Save(output);
                    // A refused save leaves the workbook as it was, including the package type a path extension selects.
                    if (commitToOwner) {
                        EnsureWithinOutputLimit(output.Length, options);
                        transaction.Commit();
                    }
                } catch {
                    output.Dispose();
                    throw;
                }
                package = new ExcelFinishedPackage(output);
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or FormatException or OverflowException) {
                return Decline(exception.Message);
            }
        }

        private bool TryApplyOwnedCellEdits(OfficeOpcEditablePackage editable, ExcelDeferredWorkbook workbook,
            (ExcelSheet Sheet, ExcelDeferredCellStore Store)[] edits, out long changedBytes) {
            changedBytes = 0;
            // Without cell edits every worksheet, the shared strings and the styles are copied as stored.
            if (edits.Length == 0) return true;
            string? sharedStringsPart = editable.GetRelatedPartName(workbook.WorkbookPartName, SharedStringsRelationshipType);
            string? stylesPart = editable.GetRelatedPartName(workbook.WorkbookPartName, StylesRelationshipType);
            if (sharedStringsPart != null && !editable.PartExists(sharedStringsPart)) return Decline("the shared strings relationship has no part");
            if (stylesPart != null && !editable.PartExists(stylesPart)) return Decline("the styles relationship has no part");

            // Changes without text, as a recalculation makes, leave the table alone unless they overwrite one of its strings.
            ExcelDeferredSharedStrings? sharedStrings = null;
            ExcelOwnedStyles? styles = null;
            bool stylesLoaded = false;

            // Shared strings are added in the order values were written, as the model adds them; a cell's last value
            // wins and its style changes apply in turn when the worksheet is merged.
            foreach ((_, ExcelDeferredCellStore store) in edits) {
                for (int index = 0; index < store.Count; index++) {
                    ref ExcelDeferredCellEdit edit = ref store[index];
                    if (edit.Kind == ExcelDeferredCellKind.Text) {
                        sharedStrings ??= ExcelDeferredSharedStrings.Load(editable, sharedStringsPart);
                        if (sharedStrings == null) return Decline("the shared strings markup needs the model");
                        sharedStrings.TryGetOrAdd(edit.Text, ExcelSheet.CellValuePlainStringPromotionSharedStringCount, out _);
                    } else if (edit.Kind is ExcelDeferredCellKind.Date or ExcelDeferredCellKind.Style && !stylesLoaded) {
                        styles = ExcelOwnedStyles.Load(editable, stylesPart);
                        stylesLoaded = true;
                        if (styles == null) return Decline("the stylesheet needs the model");
                    }
                }
            }

            ExcelDateSystem dateSystem = DateSystem;
            int addedReferences = 0, removedReferences = 0;
            foreach ((ExcelSheet sheet, ExcelDeferredCellStore store) in edits) {
                ExcelDeferredSheet entry = sheet.DeferredEntry ?? throw new InvalidOperationException("A recorded worksheet is bound to the model.");
                var cells = new ExcelDeferredSheetCells(store, text => sharedStrings?.IndexOf(text) ?? -1, date => ExcelDateSystemConverter.ToSerial(date, dateSystem));
                string? mergeReason = null;
                using (Stream source = editable.OpenPartOnce(entry.PartName, out long sourceLength)) {
                    int addedSharedReferences = 0, removedSharedReferences = 0;
                    if (!editable.TryReplacePart(entry.PartName, rest => ExcelDeferredWorksheetWriter.TryMerge(source, sourceLength, cells,
                        (baseStyle, operation) => styles?.Apply(baseStyle, operation), rest,
                        out addedSharedReferences, out removedSharedReferences, out mergeReason))) {
                        return Decline(entry.Name + ": " + mergeReason);
                    }
                    changedBytes += sourceLength;
                    addedReferences += addedSharedReferences;
                    removedReferences += removedSharedReferences;
                }
            }

            if (addedReferences != 0 || removedReferences != 0) sharedStrings ??= ExcelDeferredSharedStrings.Load(editable, sharedStringsPart);
            if (sharedStrings != null) {
                sharedStrings.AddedReferences = addedReferences;
                sharedStrings.RemovedReferences = removedReferences;
                if (!sharedStrings.TryWrite(editable, workbook.WorkbookPartName)) return Decline("the shared strings part cannot take new items");
            } else if (addedReferences != 0 || removedReferences != 0) {
                return Decline("the shared strings markup needs the model");
            }
            styles?.Write();
            return true;
        }

        private const string NewCorePropertiesPartName = "/docProps/core.xml";
        private const string CalculationChainRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "calcChain";

        /// <summary>
        /// Removes the calculation chain, as the model's save preflight does for every changed workbook; the
        /// application that opens the workbook builds a new one.
        /// </summary>
        private static void RemoveCalculationChain(OfficeOpcEditablePackage package, string workbookPartName) {
            OfficeXmlTree relationships = package.GetRelationships(workbookPartName);
            for (int relationship = relationships.FirstChildOf(relationships.Root); relationship != OfficeXmlTree.NoNode;) {
                int next = relationships.NextSiblingOf(relationship);
                if (relationships.IsElement(relationship, OfficeXmlNamespaces.PackageRelationships, "Relationship")
                    && relationships.AttributeEquals(relationship, OfficeXmlNamespaces.None, "Type", CalculationChainRelationshipType)
                    && relationships.GetAttribute(relationship, OfficeXmlNamespaces.None, "Id") is string id) {
                    string? target = package.GetRelationshipTarget(workbookPartName, id);
                    relationships.Remove(relationship);
                    if (target != null) package.DeletePart(target);
                }
                relationship = next;
            }
        }

        /// <summary>
        /// A seekable in-memory stream that refuses to grow past the in-memory save limit. It grows by adding chunks
        /// rather than copying into ever larger arrays, so building a package keeps no doubling series alive and leaves
        /// nothing large in a shared pool. Only <see cref="ToArray"/> and <see cref="PublishTo"/> allocate at the
        /// package's size.
        /// </summary>
        internal sealed class LimitedMemoryStream : Stream {
            private const int ChunkSize = 1024 * 1024;
            private readonly long? _limit;
            private readonly int _firstChunk;
            private readonly List<byte[]> _chunks = new();
            private int _length;
            private int _position;

            internal LimitedMemoryStream(int capacity, long? limit) {
                _limit = limit;
                _firstChunk = Math.Min(Math.Max(capacity, 4096), ChunkSize);
                _chunks.Add(System.Buffers.ArrayPool<byte>.Shared.Rent(_firstChunk));
            }

            public override bool CanRead => true;
            public override bool CanSeek => true;
            public override bool CanWrite => true;
            public override long Length => _length;

            public override long Position {
                get => _position;
                set => Seek(value, SeekOrigin.Begin);
            }

            private long Capacity => _firstChunk + (long)(_chunks.Count - 1) * ChunkSize;

            private void Reserve(long count) {
                long needed = _position + count;
                if (_limit is long limit && needed > limit) {
                    throw CreatePackageMaterializationLimitException($"The Excel package exceeds the {limit}-byte in-memory save limit.");
                }
                if (needed > int.MaxValue) throw CreatePackageMaterializationLimitException("The Excel package is too large to materialize as one byte array.");
                while (Capacity < needed) _chunks.Add(System.Buffers.ArrayPool<byte>.Shared.Rent(ChunkSize));
            }

            /// <summary>The chunk holding <paramref name="position"/>, the offset in it and the bytes it has from there.</summary>
            private byte[] ChunkAt(int position, out int offset, out int available) {
                if (position < _firstChunk) {
                    offset = position;
                    available = _firstChunk - position;
                    return _chunks[0];
                }
                int rest = position - _firstChunk;
                offset = rest % ChunkSize;
                available = ChunkSize - offset;
                return _chunks[1 + rest / ChunkSize];
            }

            private void CopyIn(ReadOnlySpan<byte> source) {
                while (!source.IsEmpty) {
                    byte[] chunk = ChunkAt(_position, out int offset, out int available);
                    int count = Math.Min(source.Length, available);
                    source.Slice(0, count).CopyTo(chunk.AsSpan(offset));
                    source = source.Slice(count);
                    Advance(count);
                }
            }

            private void ClearRange(int start, int end) {
                while (start < end) {
                    byte[] chunk = ChunkAt(start, out int offset, out int available);
                    int count = Math.Min(end - start, available);
                    Array.Clear(chunk, offset, count);
                    start += count;
                }
            }

            public override void Write(byte[] buffer, int offset, int count) {
                Reserve(count);
                CopyIn(buffer.AsSpan(offset, count));
            }

            public override void WriteByte(byte value) {
                Reserve(1);
                byte[] chunk = ChunkAt(_position, out int offset, out _);
                chunk[offset] = value;
                Advance(1);
            }

#if NETCOREAPP2_1_OR_GREATER || NETSTANDARD2_1_OR_GREATER
            public override void Write(ReadOnlySpan<byte> buffer) {
                Reserve(buffer.Length);
                CopyIn(buffer);
            }
#endif

            private void Advance(int count) {
                _position += count;
                if (_position > _length) _length = _position;
            }

            public override int Read(byte[] buffer, int offset, int count) {
                int total = Math.Max(0, Math.Min(count, _length - _position));
                for (int remaining = total; remaining > 0;) {
                    byte[] chunk = ChunkAt(_position, out int start, out int available);
                    int step = Math.Min(remaining, available);
                    Buffer.BlockCopy(chunk, start, buffer, offset, step);
                    offset += step;
                    remaining -= step;
                    _position += step;
                }
                return total;
            }

            public override long Seek(long offset, SeekOrigin origin) {
                long target = origin switch {
                    SeekOrigin.Begin => offset,
                    SeekOrigin.Current => _position + offset,
                    _ => _length + offset
                };
                if (target < 0 || target > int.MaxValue) throw new IOException("The position is outside the stream.");
                if (target > _length) {
                    _position = _length;
                    Reserve(target - _length);
                    ClearRange(_length, (int)target);
                    _length = (int)target;
                }
                _position = (int)target;
                return _position;
            }

            public override void SetLength(long value) {
                if (value < 0 || value > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(value));
                if (value > _length) {
                    int position = _position;
                    _position = _length;
                    Reserve(value - _length);
                    ClearRange(_length, (int)value);
                    _position = position;
                }
                _length = (int)value;
                if (_position > _length) _position = _length;
            }

            public override void Flush() {
            }

            /// <summary>Fills an empty memory stream in one allocation of the finished size and rewinds it.</summary>
            internal void PublishTo(MemoryStream destination) {
                destination.Capacity = _length;
                _position = 0;
                CopyTo(destination);
                destination.Position = 0;
            }

            /// <summary>The content from <paramref name="position"/> to the end of the chunk that holds it.</summary>
            internal ArraySegment<byte> PartAt(int position) {
                byte[] chunk = ChunkAt(position, out int offset, out int available);
                return new ArraySegment<byte>(chunk, offset, Math.Min(_length - position, available));
            }

            internal byte[] ToArray() {
                byte[] bytes = new byte[_length];
                for (int copied = 0; copied < _length;) {
                    byte[] chunk = ChunkAt(copied, out int offset, out int available);
                    int count = Math.Min(_length - copied, available);
                    Buffer.BlockCopy(chunk, offset, bytes, copied, count);
                    copied += count;
                }
                return bytes;
            }

            protected override void Dispose(bool disposing) {
                if (disposing) {
                    foreach (byte[] chunk in _chunks) System.Buffers.ArrayPool<byte>.Shared.Return(chunk);
                    _chunks.Clear();
                }
                base.Dispose(disposing);
            }
        }

        /// <summary>
        /// Pooled staging for a new memory stream, which would otherwise copy its content into ever larger arrays while a
        /// package is written; null for every other stream, including one whose capacity the caller already chose.
        /// </summary>
        private static LimitedMemoryStream? StageUnsizedMemory(Stream destination) =>
            destination is MemoryStream { Capacity: 0, Position: 0 } && destination.GetType() == typeof(MemoryStream)
                ? new LimitedMemoryStream(64 * 1024, limit: null) : null;

        private static string ModifiedTimeText() => DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'", CultureInfo.InvariantCulture);

        /// <summary>Adds core properties holding the modification time, as a save through the model does for a package without them.</summary>
        private static void CreateCoreProperties(OfficeOpcEditablePackage package) {
            string xml = "<?xml version=\"1.0\" encoding=\"utf-8\"?><cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\""
                + " xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
                + "<dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + ModifiedTimeText() + "</dcterms:modified></cp:coreProperties>";
            package.CreateBinaryPart(NewCorePropertiesPartName, "application/vnd.openxmlformats-package.core-properties+xml", System.Text.Encoding.UTF8.GetBytes(xml));
            package.AddRelationship(null, OfficeOpcPackage.CorePropertiesRelationshipType, "docProps/core.xml");
        }

    }
}
