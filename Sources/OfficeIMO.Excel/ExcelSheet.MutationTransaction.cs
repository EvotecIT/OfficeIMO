using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal ExcelMutationResult ApplyTransactionalMutation(
            Action<CancellationToken> operation,
            int affectedCells,
            ExcelMutationPlanOptions options,
            CancellationToken cancellationToken) =>
            ApplyTransactionalMutation(token => {
                operation(token);
                return affectedCells;
            }, options, cancellationToken);

        internal ExcelMutationResult ApplyTransactionalMutation(
            Func<CancellationToken, int> operation,
            ExcelMutationPlanOptions options,
            CancellationToken cancellationToken,
            bool collectDiagnostics = true) {
            ExcelMutationResult? result = null;
            Batch(_ => {
                cancellationToken.ThrowIfCancellationRequested();
                EnsureWorksheetCapturedByMutationPlanIsActive();
                var dynamicSpillState = CaptureDynamicSpillMutationState(ExcelPartRef.Workbook(_excelDocument));
                FlushPendingPartsBeforeMutationSnapshot();
                ExcelDocument.SourcePackageRollback? sourceRollback = _excelDocument.TryCaptureSourcePackageRollback(options.MaxSnapshotCharacters);
                PackageMutationSnapshot? snapshot = sourceRollback == null
                    ? PackageMutationSnapshot.Capture(_excelDocument, options.MaxSnapshotCharacters)
                    : null;
                ExcelDocument.FormulaMutationState formulaMutationState = _excelDocument.CaptureFormulaMutationState();
                var drawingHandles = _excelDocument.CaptureDrawingHandlesForReload();
                var sparklineHandles = _excelDocument.Sheets.Append(this).Distinct()
                    .Select(sheet => (Sheet: sheet, Positions: sheet.CaptureSparklineHandlePositions())).ToArray();
                var defaultWidthColumns = _excelDocument.CaptureDefaultWidthColumns();
                var movedXlsbCells = _excelDocument.CaptureMovedXlsbCells();
                try {
                    int affectedCells = operation(cancellationToken);
                    cancellationToken.ThrowIfCancellationRequested();
                    MarkRequiresSavePreparation();
                    IReadOnlyList<ExcelMutationDiagnostic> diagnostics = collectDiagnostics
                        ? _excelDocument.GetMutationDiagnostics(options.MaxDiagnostics, cancellationToken)
                        : Array.Empty<ExcelMutationDiagnostic>();
                    cancellationToken.ThrowIfCancellationRequested();
                    result = new ExcelMutationResult(
                        affectedCells,
                        diagnostics);
                } catch {
                    try {
                        if (sourceRollback != null) _excelDocument.RestoreSourcePackage(sourceRollback, drawingHandles);
                        else snapshot!.Restore();
                    } finally {
                        _excelDocument.RestoreFormulaMutationState(formulaMutationState);
                        _excelDocument.InvalidateTableLayouts();
                        ResetPendingPartsAfterMutationRollback();
                        ResetMutationCaches(drawingHandles);
                        foreach (var entry in sparklineHandles) {
                            entry.Sheet.PublishSparklineHandlePositions(entry.Positions);
                            entry.Sheet.BindSparklineHandlesToNodes();
                        }
                        RestoreDynamicSpillMutationState(dynamicSpillState);
                        _excelDocument.RestoreDefaultWidthColumns(defaultWidthColumns);
                        _excelDocument.RestoreMovedXlsbCells(movedXlsbCells);
                    }
                    throw;
                }
            });
            return result!;
        }

        private void ResetMutationCaches(IReadOnlyList<ExcelDrawingHandle.ReloadSnapshot>? drawingHandles = null) {
            RefreshDynamicSpillOwnershipAfterMutation(ExcelPartRef.Workbook(_excelDocument));
            _excelDocument.ResetMutationCachesAfterRollback(drawingHandles);
            _sheetDataCache = null;
            _lastAccessedRow = null;
            _lastAccessedCell = null;
            _lastAccessedRowIndex = 0;
            _lastAccessedCellRowIndex = 0;
            _lastAccessedCellColumnIndex = 0;
            _cellValueSharedStringIndexCache = null;
            _cellValueSharedStringTable = default;
            _cellValueDateStyleIndexes = null;
            _cellValueDurationStyleIndexes = null;
            _cellValueDefaultDateStyleIndex = null;
            _cellValueDefaultDurationStyleIndex = null;
            ClearCellTextSharedStringCache();
            ClearFindFirstCache();
            ClearHeaderCache();
        }

        /// <summary>Reads a payload-only rollback part without exceeding the unconsumed snapshot budget.</summary>
        internal static byte[] ReadMutationSnapshotPayload(
            Stream source,
            long remainingCharacters,
            long maximumCharacters) {
            if (remainingCharacters < 1) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
            }
            try {
                return OfficeStreamReader.ReadAllBytes(source, remainingCharacters);
            } catch (InvalidDataException exception) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters,
                    message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).", innerException: exception);
            }
        }

        /// <summary>Measures serialized rollback XML through a bounded sink without materializing the complete XML string.</summary>
        internal static long MeasureMutationSnapshotRoot(
            OfficeXmlNode root,
            long remainingCharacters,
            long maximumCharacters) {
            if (remainingCharacters < 1) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
            }

            using var counter = new SnapshotCharacterWriter(remainingCharacters, maximumCharacters);
            using (XmlWriter writer = XmlWriter.Create(counter, new XmlWriterSettings {
                CloseOutput = false,
                ConformanceLevel = ConformanceLevel.Fragment,
                OmitXmlDeclaration = true
            })) {
                ExcelPartRef.WriteMarkup(root, writer);
            }
            return counter.CharactersWritten;
        }

        /// <summary>
        /// Serializes rollback XML through the same budget. A compact byte copy suits grid-sized roots, which a
        /// clone would duplicate element by element for a rollback that rarely happens.
        /// </summary>
        private static byte[] CaptureMutationSnapshotXml(
            OfficeXmlNode root,
            long remainingCharacters,
            long maximumCharacters,
            out long characters) {
            if (remainingCharacters < 1) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
            }

            using var bytes = new MemoryStream();
            using var utf8 = new StreamWriter(bytes, new UTF8Encoding(false), 4096, leaveOpen: true);
            using var counter = new SnapshotCharacterWriter(remainingCharacters, maximumCharacters, utf8);
            using (XmlWriter writer = XmlWriter.Create(counter, new XmlWriterSettings {
                CloseOutput = false,
                ConformanceLevel = ConformanceLevel.Fragment,
                OmitXmlDeclaration = true,
                NewLineHandling = NewLineHandling.Entitize
            })) {
                ExcelPartRef.WriteMarkup(root, writer);
            }
            utf8.Flush();
            characters = counter.CharactersWritten;
            return bytes.ToArray();
        }

        private sealed class SnapshotCharacterWriter : TextWriter {
            private readonly long _maximumCharacters;
            private readonly long _limit;
            private readonly TextWriter? _output;
            private long _charactersWritten;

            internal SnapshotCharacterWriter(long limit, long maximumCharacters, TextWriter? output = null) {
                _limit = limit;
                _maximumCharacters = maximumCharacters;
                _output = output;
            }

            public override Encoding Encoding => Encoding.UTF8;

            internal long CharactersWritten => _charactersWritten;

            public override void Write(char value) {
                Reserve(1);
                _output?.Write(value);
            }

            public override void Write(char[] buffer, int index, int count) {
                ArgumentNullException.ThrowIfNull(buffer);
                if (index < 0 || count < 0 || index > buffer.Length - count) {
                    throw new ArgumentOutOfRangeException(nameof(index));
                }
                Reserve(count);
                _output?.Write(buffer, index, count);
            }

            public override void Write(string? value) {
                if (value != null) Reserve(value.Length);
                _output?.Write(value);
            }

            private void Reserve(long count) {
                if (count > _limit - _charactersWritten) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", _limit, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({_maximumCharacters}).");
                }
                _charactersWritten += count;
            }
        }

        private sealed class PackageMutationSnapshot {
            private readonly List<Action> _restore = new List<Action>();

            internal static PackageMutationSnapshot Capture(ExcelDocument document, long maximumCharacters) {
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(document);
                var snapshot = new PackageMutationSnapshot();
                long characters = 0;

                void AddRoot(ExcelPartRef part, ExcelPartRef parent = default, bool save = false) {
                    OfficeXmlNode root = part.Root;
                    if (root.IsNone) return;
                    string? relationshipId = parent.GetIdOfPart(part);
                    characters = checked(characters + MeasureMutationSnapshotRoot(
                        root, maximumCharacters - characters, maximumCharacters));
                    OfficeXmlNode clone = ExcelPartRef.CloneSnapshotRoot(root);
                    snapshot._restore.Add(() => {
                        ExcelPartRef restored = relationshipId == null
                            ? part : RestorePartRelationship(parent, part.Kind, relationshipId);
                        restored.AttachSnapshotRoot(clone);
                        if (save) restored.SaveRoot();
                    });
                }

                void AddXmlRoot(ExcelPartRef part) {
                    OfficeXmlNode root = part.Root;
                    if (root.IsNone) return;
                    byte[] xml = CaptureMutationSnapshotXml(root, maximumCharacters - characters, maximumCharacters, out long written);
                    characters = checked(characters + written);
                    snapshot._restore.Add(() => part.AttachSharedStringSnapshot(xml));
                }

                static ExcelPartRef RestorePartRelationship(ExcelPartRef parent, ExcelPartKind kind, string relationshipId) {
                    ExcelPartRef existing = parent.GetPartById(relationshipId);
                    if (existing.IsNone) return parent.AddNewPart(kind, relationshipId);
                    if (existing.Kind == kind) return existing;
                    throw new InvalidOperationException(
                        $"Relationship '{relationshipId}' was restored with an incompatible package-part type.");
                }

                void AddPartPayload(ExcelPartRef parent, ExcelPartRef part) {
                    string relationshipId = parent.GetIdOfPart(part)!;
                    bool pivot = part.Kind is ExcelPartKind.Pivot or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.PivotCacheRecords;
                    byte[] bytes = CapturePayload(part, isPivotXml: pivot);
                    bool wasWrittenPivot = part.HasWrittenPivotSnapshot;
                    snapshot._restore.Add(() => {
                        ExcelPartRef restoredPart = RestorePartRelationship(parent, part.Kind, relationshipId);
                        restoredPart.RestoreSnapshotPayload(bytes, pivot, wasWrittenPivot);
                    });
                }

                byte[] CapturePayload(ExcelPartRef part, bool isPivotXml = false) {
                    using Stream source = part.OpenRead();
                    long remaining = maximumCharacters - characters;
                    // Reserve bounded storage for the original bytes and apply the character budget to pivot XML.
                    long maximumBytes = isPivotXml
                        ? (remaining <= (long.MaxValue - 4) / 4 ? remaining * 4 + 4 : long.MaxValue)
                        : remaining;
                    byte[] bytes = ReadMutationSnapshotPayload(source, maximumBytes, maximumCharacters);
                    if (!isPivotXml || bytes.Length == 0) {
                        characters = checked(characters + bytes.Length);
                        return bytes;
                    }

                    using var input = new MemoryStream(bytes, writable: false);
                    using var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
                    using var counter = new SnapshotCharacterWriter(remaining, maximumCharacters);
                    using (XmlWriter writer = XmlWriter.Create(counter, new XmlWriterSettings {
                        OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize
                    })) writer.WriteNode(reader, defattr: false);
                    characters = checked(characters + counter.CharactersWritten);
                    return bytes;
                }

                static string GetTargetExtension(ExcelPartRef part) {
                    string extension = Path.GetExtension(part.Name).TrimStart('.');
                    return extension.Length == 0 ? "bin" : extension;
                }

                void AddExtendedPartGraph(ExcelPartRef parent, ExcelPartRef part) {
                    string relationshipId = parent.GetIdOfPart(part)!;
                    string relationshipType = part.RelationshipType!;
                    string contentType = part.ContentType;
                    string targetExtension = GetTargetExtension(part);
                    byte[] payload = CapturePayload(part);
                    var children = part.Parts.Select(pair => {
                        ExcelPartRef child = pair.Part;
                        if (child.Kind != ExcelPartKind.Extended) {
                            throw new InvalidDataException(
                                $"Rich-value relationship part '{part.Uri}' contains unsupported child part '{child.Uri}'.");
                        }
                        return (
                            pair.Id,
                            RelationshipType: child.RelationshipType!,
                            ContentType: child.ContentType,
                            TargetExtension: GetTargetExtension(child),
                            Payload: CapturePayload(child));
                    }).ToArray();
                    snapshot._restore.Add(() => {
                        ExcelPartRef restored = parent.GetPartById(relationshipId);
                        if (restored.Kind != ExcelPartKind.Extended) {
                            restored = parent.AddExtendedPart(relationshipType, contentType, targetExtension, relationshipId);
                        }
                        restored.Feed(payload);
                        var baselineIds = new HashSet<string>(children.Select(child => child.Id), StringComparer.Ordinal);
                        foreach (var current in restored.Parts.Where(pair => !baselineIds.Contains(pair.Id)).ToList()) {
                            restored.DeletePart(current.Id);
                        }
                        foreach (var child in children) {
                            ExcelPartRef restoredChild = restored.GetPartById(child.Id);
                            if (restoredChild.Kind != ExcelPartKind.Extended) {
                                restoredChild = restored.AddExtendedPart(child.RelationshipType, child.ContentType, child.TargetExtension, child.Id);
                            }
                            restoredChild.Feed(child.Payload);
                        }
                    });
                }

                AddRoot(workbookPart);
                AddRoot(workbookPart.FirstPartOfKind(ExcelPartKind.Connections));
                foreach (ExcelPartRef connectionPart in workbookPart.PartsOfKind(ExcelPartKind.Extended)
                    .Where(part => string.Equals(part.RelationshipType, WorkbookConnectionRelationshipType, StringComparison.Ordinal)
                        || string.Equals(part.ContentType, WorkbookConnectionContentType, StringComparison.OrdinalIgnoreCase))) {
                    AddExtendedPartGraph(workbookPart, connectionPart);
                }
                snapshot._restore.Add(document.CaptureWorkbookStylesForRollback(
                    maximumCharacters - characters, maximumCharacters, out long styleCharacters));
                characters = checked(characters + styleCharacters);
                AddXmlRoot(workbookPart.FirstPartOfKind(ExcelPartKind.SharedStrings));
                AddRoot(workbookPart.FirstPartOfKind(ExcelPartKind.CellMetadata), workbookPart, save: true);
                foreach (ExcelPartRef part in workbookPart.PartsOfKind(ExcelPartKind.RichValues)
                    .Concat(workbookPart.PartsOfKind(ExcelPartKind.RichValueStructures))) {
                    AddRoot(part, workbookPart, save: true);
                }
                foreach (ExcelPartRef relationships in workbookPart.PartsOfKind(ExcelPartKind.Extended)
                    .Where(part => string.Equals(part.RelationshipType, RichValueRelRelationshipType, StringComparison.Ordinal))) {
                    AddExtendedPartGraph(workbookPart, relationships);
                }
                foreach (ExcelPartRef part in workbookPart.PartsOfKind(ExcelPartKind.SlicerCache)
                    .Concat(workbookPart.PartsOfKind(ExcelPartKind.TimelineCache))) {
                    AddPartPayload(workbookPart, part);
                }

                OfficeXmlNode chain = workbookPart.FirstPartOfKind(ExcelPartKind.CalculationChain).Root;
                if (chain.Exists) {
                    characters = checked(characters + MeasureMutationSnapshotRoot(
                        chain, maximumCharacters - characters, maximumCharacters));
                    OfficeXmlNode clone = ExcelPartRef.CloneSnapshotRoot(chain);
                    snapshot._restore.Add(() => {
                        ExcelPartRef restored = workbookPart.FirstPartOfKind(ExcelPartKind.CalculationChain);
                        if (restored.IsNone) restored = workbookPart.AddNewPart(ExcelPartKind.CalculationChain);
                        restored.AttachSnapshotRoot(clone);
                    });
                } else {
                    snapshot._restore.Add(() => workbookPart.DeletePart(workbookPart.FirstPartOfKind(ExcelPartKind.CalculationChain)));
                }

                void AddDrawingRoots(ExcelPartRef drawingsPart) {
                    AddRoot(drawingsPart);
                    foreach (ExcelPartRef part in drawingsPart.PartsOfKind(ExcelPartKind.Chart)
                        .Concat(drawingsPart.PartsOfKind(ExcelPartKind.ExtendedChart))) {
                        AddRoot(part);
                    }
                }

                foreach (ExcelPartRef worksheetPart in workbookPart.PartsOfKind(ExcelPartKind.Worksheet)) {
                    ExcelSheet owner = document.GetWorksheetForPart(worksheetPart);
                    ExcelWorksheetGrid grid = owner.GetOrCreateSheetData();
                    long available = maximumCharacters - characters;
                    if (available < 1) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
                    }
                    long limit = available >= int.MaxValue / 4 ? int.MaxValue : available * 4;
                    using var worksheetSnapshot = new OfficeBoundedMemoryStream(limit);
                    try {
                        ExcelSheet.WriteWorksheet(grid, worksheetSnapshot);
                    } catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) {
                        // The byte cap only bounds the copy; running past it means the character budget is spent.
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters,
                            message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).", innerException: exception);
                    }
                    byte[] worksheetBytes = worksheetSnapshot.ToArray();
                    characters = checked(characters + Encoding.UTF8.GetCharCount(worksheetBytes));
                    if (characters > maximumCharacters) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
                    }
                    snapshot._restore.Add(() => {
                        using var source = new MemoryStream(worksheetBytes, writable: false);
                        owner.AttachWorksheetGrid(worksheetPart.LoadGridFromSnapshot(source));
                    });
                    var hyperlinkRelationships = worksheetPart.Hyperlinks().ToArray();
                    characters = checked(characters + hyperlinkRelationships.Sum(relationship =>
                        relationship.Id.Length + relationship.Target.OriginalString.Length));
                    if (characters > maximumCharacters) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message: $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
                    }
                    snapshot._restore.Add(() => {
                        var baselineIds = new HashSet<string>(
                            hyperlinkRelationships.Select(relationship => relationship.Id),
                            StringComparer.Ordinal);
                        foreach (var relationship in worksheetPart.Hyperlinks().ToList()) {
                            if (!baselineIds.Contains(relationship.Id)) worksheetPart.RemoveHyperlink(relationship.Id);
                        }
                        foreach (var baseline in hyperlinkRelationships) {
                            var current = worksheetPart.Hyperlinks().FirstOrDefault(relationship => relationship.Id == baseline.Id);
                            if (current.Target == baseline.Target && current.IsExternal == baseline.IsExternal) continue;
                            if (current.Id != null) worksheetPart.RemoveHyperlink(current.Id);
                            worksheetPart.AddHyperlink(baseline.Target, baseline.IsExternal, baseline.Id);
                        }
                    });
                    foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.WorksheetComments)
                        .Concat(worksheetPart.PartsOfKind(ExcelPartKind.ThreadedComments))
                        .Concat(worksheetPart.PartsOfKind(ExcelPartKind.NamedSheetViews))) {
                        if (part.Root.IsNone) AddPartPayload(worksheetPart, part);
                        else AddRoot(part, worksheetPart);
                    }
                    foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Slicers)
                        .Concat(worksheetPart.PartsOfKind(ExcelPartKind.Timeline))) {
                        AddPartPayload(worksheetPart, part);
                    }
                    AddDrawingRoots(worksheetPart.Drawings);
                    foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        AddRoot(part, worksheetPart);
                        foreach (ExcelPartRef queryPart in part.PartsOfKind(ExcelPartKind.QueryTable)) AddRoot(queryPart, part);
                    }
                    foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.QueryTable)) AddRoot(part);
                    foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Pivot)) AddPartPayload(worksheetPart, part);
                }
                foreach (ExcelPartRef part in workbookPart.PartsOfKind(ExcelPartKind.Chartsheet)) AddDrawingRoots(part.Drawings);
                foreach (ExcelPartRef part in workbookPart.PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                    AddPartPayload(workbookPart, part);
                    foreach (ExcelPartRef records in part.PartsOfKind(ExcelPartKind.PivotCacheRecords)) AddPartPayload(part, records);
                }
                foreach (ExcelPartRef worksheet in workbookPart.PartsOfKind(ExcelPartKind.Worksheet)) {
                    foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.VmlDrawing)) AddPartPayload(worksheet, part);
                }
                var relationshipBaselines = new Dictionary<ExcelPartRef, HashSet<string>>();
                var pending = new Stack<ExcelPartRef>();
                pending.Push(workbookPart);
                while (pending.Count > 0) {
                    ExcelPartRef parent = pending.Pop();
                    if (relationshipBaselines.ContainsKey(parent)) continue;
                    var parts = parent.Parts.ToArray();
                    relationshipBaselines[parent] = new HashSet<string>(parts.Select(pair => pair.Id), StringComparer.Ordinal);
                    foreach (var pair in parts) pending.Push(pair.Part);
                }
                snapshot._restore.Add(() => {
                    foreach (var baseline in relationshipBaselines) {
                        string[] added;
                        try {
                            added = baseline.Key.Parts.Select(pair => pair.Id).Where(id => !baseline.Value.Contains(id)).ToArray();
                        } catch (InvalidOperationException) {
                            continue;
                        }
                        foreach (string relationship in added) baseline.Key.DeletePart(relationship);
                    }
                });
                return snapshot;
            }

            internal void Restore() {
                for (int index = _restore.Count - 1; index >= 0; index--) _restore[index]();
            }
        }
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private IEnumerable<ExcelSheet> EnumerateDynamicSpillMutationSheets() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef currentPart = WorksheetMetadataPart;
            foreach (OfficeXmlNode element in workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet")) {
                ExcelPartRef part = workbook.GetPartById(element.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (part.Kind != ExcelPartKind.Worksheet) continue;
                yield return part == currentPart ? this
                    : new ExcelSheet(_excelDocument, workbook, element, registerSheetWrapper: false);
            }
        }

        // Keep evidence attached to the cells actually written or independently qualified.
        // Structural edits move these nodes; adopting arbitrary current values would hide external edits.
        private static void RefreshDynamicSpillOwnershipAfterMutation(ExcelPartRef workbook) {
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                if (!DynamicSpillOwnership.ByPart.TryGetValue(part.Identity!, out DynamicSpillOwnership? ownership)) continue;
                ownership.WriteIndexInitialized = false;
                var moved = new Dictionary<long, DynamicSpillCacheSnapshot>();
                if (!TryGetLoadedGrid(part, out ExcelWorksheetGrid grid)) continue;
                foreach (DynamicSpillCacheSnapshot snapshot in ownership.Cells.Values) {
                    ExcelFormulaCell cell = snapshot.SourceCell;
                    if (cell.Record is not GridFormulaCellRecord record
                        || !ExcelA1.TryParseCellReferenceFast(cell.Reference, out int row, out int column)) continue;
                    // The transaction owns the existing worksheet elements. Compare their identity after a move
                    // instead of trusting a new cell that happens to carry the same value or position.
                    if (ReferenceEquals(record.Cell.Row?.Grid, grid) && MatchesDynamicSpillSnapshot(cell, snapshot)) {
                        moved[DynamicCellKey(row, column)] = snapshot;
                    }
                }
                ownership.Cells.Clear();
                foreach (var item in moved) ownership.Cells.Add(item.Key, item.Value);
                // Source XML no longer describes the structurally edited tree.
                ownership.OriginalFingerprint = null;
                ownership.OriginalScanAttempted = true;
                ownership.WrittenOwners.Clear();
            }
        }

        private Dictionary<Uri, DynamicSpillOwnership> CaptureDynamicSpillMutationState(ExcelPartRef workbook) {
            // Qualify untouched package caches before structural edits invalidate their baseline.
            // Reference rewrites can also affect arrays on other worksheets.
            foreach (ExcelSheet sheet in EnumerateDynamicSpillMutationSheets()) {
                sheet.CaptureOriginalDynamicSpillFingerprintIfSafe();
                if (DynamicSpillOwnership.ByPart.TryGetValue(sheet.WorksheetMetadataPart.Identity!, out DynamicSpillOwnership? original)
                    && original.OriginalFingerprint != null && !original.OriginalScanAttempted)
                    sheet.TryCaptureOriginalDynamicSpillCaches(sheet.BuildFixedArraySheetIndex());
            }
            var state = new Dictionary<Uri, DynamicSpillOwnership>();
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                if (!DynamicSpillOwnership.ByPart.TryGetValue(part.Identity!, out DynamicSpillOwnership? ownership)) continue;
                var copy = new DynamicSpillOwnership {
                    OriginalFingerprintAttempted = ownership.OriginalFingerprintAttempted,
                    OriginalFingerprint = ownership.OriginalFingerprint,
                    OriginalScanAttempted = ownership.OriginalScanAttempted
                };
                foreach (var item in ownership.Cells)
                    copy.Cells.Add(item.Key, new DynamicSpillCacheSnapshot {
                        Type = item.Value.Type, Value = item.Value.Value, ValueMetaIndex = item.Value.ValueMetaIndex
                    });
                foreach (long key in ownership.WrittenOwners) copy.WrittenOwners.Add(key);
                state.Add(part.Uri, copy);
            }
            return state;
        }

        private void RestoreDynamicSpillMutationState(Dictionary<Uri, DynamicSpillOwnership> state) {
            foreach (ExcelSheet sheet in EnumerateDynamicSpillMutationSheets()) {
                ExcelPartRef part = sheet.WorksheetMetadataPart;
                DynamicSpillOwnership.ByPart.Remove(part.Identity!);
                if (!state.TryGetValue(part.Uri, out DynamicSpillOwnership? ownership)) continue;
                ExcelFormulaSheetModel model = sheet.FormulaModel;
                foreach (var entry in ownership.Cells) {
                    int row = (int)(entry.Key >> 15);
                    int column = (int)(entry.Key & 0x7FFF);
                    var cell = new ExcelFormulaCell(model.Find(row, column));
                    if (cell.Record != null && MatchesDynamicSpillSnapshot(cell, entry.Value)) entry.Value.SourceCell = cell;
                }
                DynamicSpillOwnership.ByPart.Add(part.Identity!, ownership);
            }
        }
    }
}
