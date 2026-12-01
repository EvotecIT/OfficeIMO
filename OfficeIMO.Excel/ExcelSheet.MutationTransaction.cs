using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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
            CancellationToken cancellationToken) {
            ExcelMutationResult? result = null;
            Batch(_ => {
                cancellationToken.ThrowIfCancellationRequested();
                EnsureWorksheetCapturedByMutationPlanIsActive();
                var dynamicSpillState = CaptureDynamicSpillMutationState(_excelDocument.WorkbookPartRoot);
                FlushPendingPartsBeforeMutationSnapshot();
                ExcelDocument.SourcePackageRollback? sourceRollback = _excelDocument.TryCaptureSourcePackageRollback(options.MaximumSnapshotCharacters);
                PackageMutationSnapshot? snapshot = sourceRollback == null
                    ? PackageMutationSnapshot.Capture(_excelDocument, options.MaximumSnapshotCharacters)
                    : null;
                ExcelDocument.FormulaMutationState formulaMutationState = _excelDocument.CaptureFormulaMutationState();
                var drawingHandles = _excelDocument.CaptureDrawingHandlesForReload();
                var sparklineHandles = _excelDocument.Sheets.Append(this).Distinct()
                    .Select(sheet => (Sheet: sheet, Positions: sheet.CaptureSparklineHandlePositions())).ToArray();
                var defaultWidthColumns = _excelDocument.CaptureDefaultWidthColumns();
                try {
                    int affectedCells = operation(cancellationToken);
                    cancellationToken.ThrowIfCancellationRequested();
                    MarkRequiresSavePreparation();
                    IReadOnlyList<ExcelMutationDiagnostic> diagnostics =
                        _excelDocument.GetMutationDiagnostics(options.MaximumDiagnostics, cancellationToken);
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
                            entry.Sheet.BindSparklineHandlesToSdk();
                        }
                        RestoreDynamicSpillMutationState(dynamicSpillState);
                        _excelDocument.RestoreDefaultWidthColumns(defaultWidthColumns);
                    }
                    throw;
                }
            });
            return result!;
        }

        private void ResetMutationCaches(IReadOnlyList<ExcelDrawingHandle.ReloadSnapshot>? drawingHandles = null) {
            RefreshDynamicSpillOwnershipAfterMutation(_excelDocument.WorkbookPartRoot);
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
                throw new InvalidOperationException(
                    $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
            }
            try {
                return OfficeStreamReader.ReadAllBytes(source, remainingCharacters);
            } catch (InvalidDataException exception) {
                throw new InvalidOperationException(
                    $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).",
                    exception);
            }
        }

        /// <summary>Measures serialized rollback XML through a bounded sink without materializing the complete XML string.</summary>
        internal static long MeasureMutationSnapshotRoot(
            OpenXmlPartRootElement root,
            long remainingCharacters,
            long maximumCharacters) {
            ArgumentNullException.ThrowIfNull(root);
            if (remainingCharacters < 1) {
                throw new InvalidOperationException(
                    $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
            }

            using var counter = new SnapshotCharacterWriter(remainingCharacters, maximumCharacters);
            using (XmlWriter writer = XmlWriter.Create(counter, new XmlWriterSettings {
                CloseOutput = false,
                ConformanceLevel = ConformanceLevel.Fragment,
                OmitXmlDeclaration = true
            })) {
                root.WriteTo(writer);
            }
            return counter.CharactersWritten;
        }

        /// <summary>
        /// Serializes rollback XML through the same budget. A compact byte copy suits grid-sized roots, which a
        /// clone would duplicate element by element for a rollback that rarely happens.
        /// </summary>
        private static byte[] CaptureMutationSnapshotXml(
            OpenXmlPartRootElement root,
            long remainingCharacters,
            long maximumCharacters,
            out long characters) {
            if (remainingCharacters < 1) {
                throw new InvalidOperationException(
                    $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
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
                root.WriteTo(writer);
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
                    throw new InvalidOperationException(
                        $"Transactional snapshot exceeds MaximumSnapshotCharacters ({_maximumCharacters}).");
                }
                _charactersWritten += count;
            }
        }

        private sealed class PackageMutationSnapshot {
            private readonly List<Action> _restore = new List<Action>();

            internal static PackageMutationSnapshot Capture(ExcelDocument document, long maximumCharacters) {
                WorkbookPart workbookPart = document.WorkbookPartRoot;
                var snapshot = new PackageMutationSnapshot();
                long characters = 0;
                void AddRoot<T>(T? root, Action<T> restore) where T : OpenXmlPartRootElement {
                    if (root == null) return;
                    characters = checked(characters + MeasureMutationSnapshotRoot(
                        root,
                        maximumCharacters - characters,
                        maximumCharacters));
                    T clone = (T)root.CloneNode(true);
                    snapshot._restore.Add(() => restore(clone));
                }

                void AddXmlRoot<T>(T? root, Func<string, T> parse, Action<T> restore) where T : OpenXmlPartRootElement {
                    if (root == null) return;
                    byte[] xml = CaptureMutationSnapshotXml(root, maximumCharacters - characters, maximumCharacters, out long written);
                    characters = checked(characters + written);
                    snapshot._restore.Add(() => restore(parse(Encoding.UTF8.GetString(xml))));
                }

                TPart RestorePartRelationship<TPart>(
                    OpenXmlPartContainer parent,
                    string relationshipId) where TPart : OpenXmlPart, IFixedContentTypePart {
                    foreach (IdPartPair pair in parent.Parts) {
                        if (!string.Equals(pair.RelationshipId, relationshipId, StringComparison.Ordinal)) continue;
                        return pair.OpenXmlPart as TPart
                            ?? throw new InvalidOperationException(
                                $"Relationship '{relationshipId}' was restored with an incompatible package-part type.");
                    }
                    return parent.AddNewPart<TPart>(relationshipId);
                }

                void AddPartRoot<TPart, TRoot>(
                    OpenXmlPartContainer parent,
                    TPart part,
                    TRoot? root,
                    Action<TPart, TRoot> restoreRoot)
                    where TPart : OpenXmlPart, IFixedContentTypePart
                    where TRoot : OpenXmlPartRootElement {
                    if (root == null) return;
                    string relationshipId = parent.GetIdOfPart(part);
                    characters = checked(characters + MeasureMutationSnapshotRoot(
                        root,
                        maximumCharacters - characters,
                        maximumCharacters));
                    TRoot clone = (TRoot)root.CloneNode(true);
                    snapshot._restore.Add(() => restoreRoot(
                        RestorePartRelationship<TPart>(parent, relationshipId),
                        (TRoot)clone.CloneNode(true)));
                }

                void AddPartPayload<TPart>(
                    OpenXmlPartContainer parent,
                    TPart part) where TPart : OpenXmlPart, IFixedContentTypePart {
                    string relationshipId = parent.GetIdOfPart(part);
                    byte[] bytes = CapturePayload(part, isPivotXml: part.IsOwnedPivotPart());
                    bool wasWrittenPivot = part.HasWrittenPivotPayload();
                    snapshot._restore.Add(() => {
                        TPart restoredPart = RestorePartRelationship<TPart>(parent, relationshipId);
                        using var restore = new MemoryStream(bytes, writable: false);
                        if (restoredPart.IsOwnedPivotPart()) restoredPart.ClearPivotXml();
                        restoredPart.FeedData(restore);
                        if (wasWrittenPivot) restoredPart.MarkWrittenPivotPayload();
                    });
                }

                byte[] CapturePayload(OpenXmlPart part, bool isPivotXml = false) {
                    using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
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

                static string GetTargetExtension(OpenXmlPart part) {
                    string extension = Path.GetExtension(part.Uri.OriginalString).TrimStart('.');
                    return extension.Length == 0 ? "bin" : extension;
                }

                void AddExtendedPartGraph(OpenXmlPartContainer parent, ExtendedPart part) {
                    string relationshipId = parent.GetIdOfPart(part);
                    string relationshipType = part.RelationshipType;
                    string contentType = part.ContentType;
                    string targetExtension = GetTargetExtension(part);
                    byte[] payload = CapturePayload(part);
                    var children = part.Parts.Select(pair => {
                        if (pair.OpenXmlPart is not ExtendedPart child) {
                            throw new InvalidDataException(
                                $"Rich-value relationship part '{part.Uri}' contains unsupported child part '{pair.OpenXmlPart.Uri}'.");
                        }
                        return (
                            pair.RelationshipId,
                            RelationshipType: child.RelationshipType,
                            ContentType: child.ContentType,
                            TargetExtension: GetTargetExtension(child),
                            Payload: CapturePayload(child));
                    }).ToArray();
                    snapshot._restore.Add(() => {
                        ExtendedPart? restoredPart = parent.Parts
                            .Where(pair => string.Equals(pair.RelationshipId, relationshipId, StringComparison.Ordinal))
                            .Select(pair => pair.OpenXmlPart)
                            .OfType<ExtendedPart>()
                            .FirstOrDefault();
                        restoredPart ??= parent.AddExtendedPart(
                            relationshipType,
                            contentType,
                            targetExtension,
                            relationshipId);
                        using (var restore = new MemoryStream(payload, writable: false)) restoredPart.FeedData(restore);

                        var baselineIds = new HashSet<string>(children.Select(child => child.RelationshipId), StringComparer.Ordinal);
                        foreach (IdPartPair current in restoredPart.Parts
                            .Where(pair => !baselineIds.Contains(pair.RelationshipId)).ToList()) {
                            restoredPart.DeletePart(current.RelationshipId);
                        }
                        foreach (var child in children) {
                            ExtendedPart? restoredChild = restoredPart.Parts
                                .Where(pair => string.Equals(pair.RelationshipId, child.RelationshipId, StringComparison.Ordinal))
                                .Select(pair => pair.OpenXmlPart)
                                .OfType<ExtendedPart>()
                                .FirstOrDefault();
                            restoredChild ??= restoredPart.AddExtendedPart(
                                child.RelationshipType,
                                child.ContentType,
                                child.TargetExtension,
                                child.RelationshipId);
                            using var childRestore = new MemoryStream(child.Payload, writable: false);
                            restoredChild.FeedData(childRestore);
                        }
                    });
                }

                AddRoot(workbookPart.Workbook, value => workbookPart.Workbook = value);
                AddRoot(workbookPart.ConnectionsPart?.Connections, value => workbookPart.ConnectionsPart!.Connections = value);
                foreach (ExtendedPart connectionPart in workbookPart.Parts
                    .Select(pair => pair.OpenXmlPart)
                    .OfType<ExtendedPart>()
                    .Where(part => string.Equals(
                            part.RelationshipType,
                            WorkbookConnectionRelationshipType,
                            StringComparison.Ordinal)
                        || string.Equals(
                            part.ContentType,
                            WorkbookConnectionContentType,
                            StringComparison.OrdinalIgnoreCase))) {
                    AddExtendedPartGraph(workbookPart, connectionPart);
                }
                snapshot._restore.Add(ExcelDocument.CaptureWorkbookStylesForRollback(
                    workbookPart, maximumCharacters - characters, maximumCharacters, out long styleCharacters));
                characters = checked(characters + styleCharacters);
                AddXmlRoot(workbookPart.SharedStringTablePart?.SharedStringTable, static xml => new SharedStringTable(xml), value => workbookPart.SharedStringTablePart!.SharedStringTable = value);
                CellMetadataPart? cellMetadataPart = workbookPart.CellMetadataPart;
                if (cellMetadataPart != null) {
                    AddPartRoot(
                        workbookPart,
                        cellMetadataPart,
                        cellMetadataPart.Metadata,
                        (restoredPart, value) => {
                            restoredPart.Metadata = value;
                            value.Save();
                        });
                }
                foreach (RdRichValuePart part in workbookPart.RdRichValueParts) {
                    AddPartRoot(
                        workbookPart,
                        part,
                        part.RichValueData,
                        (restoredPart, value) => {
                            restoredPart.RichValueData = value;
                            value.Save();
                        });
                }
                foreach (RdRichValueStructurePart part in workbookPart.GetPartsOfType<RdRichValueStructurePart>()) {
                    AddPartRoot(
                        workbookPart,
                        part,
                        part.RichValueStructures,
                        (restoredPart, value) => {
                            restoredPart.RichValueStructures = value;
                            value.Save();
                        });
                }
                foreach (ExtendedPart richValueRelationships in workbookPart.Parts
                    .Select(pair => pair.OpenXmlPart)
                    .OfType<ExtendedPart>()
                    .Where(part => string.Equals(
                        part.RelationshipType,
                        RichValueRelRelationshipType,
                        StringComparison.Ordinal))) {
                    AddExtendedPartGraph(workbookPart, richValueRelationships);
                }
                foreach (SlicerCachePart part in workbookPart.SlicerCacheParts) {
                    AddPartPayload(workbookPart, part);
                }
                foreach (TimeLineCachePart part in workbookPart.TimeLineCacheParts) {
                    AddPartPayload(workbookPart, part);
                }
                CalculationChainPart? calculationChainPart = workbookPart.CalculationChainPart;
                if (calculationChainPart?.CalculationChain != null) {
                    characters = checked(characters + MeasureMutationSnapshotRoot(
                        calculationChainPart.CalculationChain,
                        maximumCharacters - characters,
                        maximumCharacters));
                    CalculationChain clone = (CalculationChain)calculationChainPart.CalculationChain.CloneNode(true);
                    snapshot._restore.Add(() => {
                        CalculationChainPart restoredPart = workbookPart.CalculationChainPart
                            ?? workbookPart.AddNewPart<CalculationChainPart>();
                        restoredPart.CalculationChain = (CalculationChain)clone.CloneNode(true);
                    });
                } else {
                    snapshot._restore.Add(() => {
                        CalculationChainPart? createdPart = workbookPart.CalculationChainPart;
                        if (createdPart != null) workbookPart.DeletePart(createdPart);
                    });
                }
                void AddDrawingRoots(DrawingsPart? drawingsPart) {
                    if (drawingsPart == null) return;
                    AddRoot(drawingsPart.WorksheetDrawing, value => drawingsPart.WorksheetDrawing = value);
                    foreach (ChartPart part in drawingsPart.ChartParts) {
                        AddRoot(part.ChartSpace, value => part.ChartSpace = value);
                    }
                    foreach (ExtendedChartPart part in drawingsPart.ExtendedChartParts) {
                        AddRoot(part.ChartSpace, value => part.ChartSpace = value);
                    }
                }

                foreach (WorksheetPart worksheetPart in workbookPart.WorksheetParts) {
                    ExcelSheet owner = document.GetWorksheetForPart(worksheetPart);
                    ExcelWorksheetGrid grid = owner.GetOrCreateSheetData();
                    long available = maximumCharacters - characters;
                    long limit = available >= int.MaxValue / 4 ? int.MaxValue : Math.Max(available * 4, 1);
                    using var worksheetSnapshot = new OfficeBoundedMemoryStream(limit);
                    ExcelSheet.WriteWorksheet(grid, worksheetSnapshot);
                    byte[] worksheetBytes = worksheetSnapshot.ToArray();
                    characters = checked(characters + Encoding.UTF8.GetCharCount(worksheetBytes));
                    if (characters > maximumCharacters) {
                        throw new InvalidOperationException(
                            $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
                    }
                    snapshot._restore.Add(() => {
                        using var source = new MemoryStream(worksheetBytes, writable: false);
                        owner.AttachWorksheetGrid(LoadGridFromSnapshot(worksheetPart, source));
                    });
                    var hyperlinkRelationships = worksheetPart.HyperlinkRelationships
                        .Select(relationship => (
                            relationship.Id,
                            relationship.Uri,
                            relationship.IsExternal))
                        .ToArray();
                    characters = checked(characters + hyperlinkRelationships.Sum(relationship =>
                        relationship.Id.Length + relationship.Uri.OriginalString.Length));
                    if (characters > maximumCharacters) {
                        throw new InvalidOperationException($"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
                    }
                    snapshot._restore.Add(() => {
                        var baselineIds = new HashSet<string>(
                            hyperlinkRelationships.Select(relationship => relationship.Id),
                            StringComparer.Ordinal);
                        foreach (HyperlinkRelationship relationship in worksheetPart.HyperlinkRelationships.ToList()) {
                            if (!baselineIds.Contains(relationship.Id)) {
                                worksheetPart.DeleteReferenceRelationship(relationship);
                            }
                        }
                        foreach (var baseline in hyperlinkRelationships) {
                            HyperlinkRelationship? current = worksheetPart.HyperlinkRelationships
                                .FirstOrDefault(relationship => string.Equals(relationship.Id, baseline.Id, StringComparison.Ordinal));
                            if (current != null
                                && current.Uri == baseline.Uri
                                && current.IsExternal == baseline.IsExternal) continue;
                            if (current != null) worksheetPart.DeleteReferenceRelationship(current);
                            worksheetPart.AddHyperlinkRelationship(
                                baseline.Uri,
                                baseline.IsExternal,
                                baseline.Id);
                        }
                    });
                    WorksheetCommentsPart? commentsPart = worksheetPart.WorksheetCommentsPart;
                    if (commentsPart != null) {
                        if (commentsPart.Comments == null) AddPartPayload(worksheetPart, commentsPart);
                        else {
                            AddPartRoot(
                                worksheetPart,
                                commentsPart,
                                commentsPart.Comments,
                                (part, value) => part.Comments = value);
                        }
                    }
                    foreach (WorksheetThreadedCommentsPart part in worksheetPart.WorksheetThreadedCommentsParts) {
                        if (part.ThreadedComments == null) AddPartPayload(worksheetPart, part);
                        else {
                            AddPartRoot(
                                worksheetPart,
                                part,
                                part.ThreadedComments,
                                (restoredPart, value) => restoredPart.ThreadedComments = value);
                        }
                    }
                    foreach (NamedSheetViewsPart part in worksheetPart.NamedSheetViewsParts) {
                        if (part.NamedSheetViews == null) AddPartPayload(worksheetPart, part);
                        else {
                            AddPartRoot(
                                worksheetPart,
                                part,
                                part.NamedSheetViews,
                                (restoredPart, value) => restoredPart.NamedSheetViews = value);
                        }
                    }
                    foreach (SlicersPart part in worksheetPart.SlicersParts) {
                        AddPartPayload(worksheetPart, part);
                    }
                    foreach (TimeLinePart part in worksheetPart.TimeLineParts) {
                        AddPartPayload(worksheetPart, part);
                    }
                    AddDrawingRoots(worksheetPart.DrawingsPart);
                    foreach (TableDefinitionPart part in worksheetPart.TableDefinitionParts) {
                        AddPartRoot(
                            worksheetPart,
                            part,
                            part.Table,
                            (restoredPart, value) => restoredPart.Table = value);
                        foreach (QueryTablePart queryPart in part.QueryTableParts) {
                            AddPartRoot(
                                part,
                                queryPart,
                                queryPart.QueryTable,
                                (restoredPart, value) => restoredPart.QueryTable = value);
                        }
                    }
                    foreach (QueryTablePart part in worksheetPart.QueryTableParts) {
                        AddRoot(part.QueryTable, value => part.QueryTable = value);
                    }
                    foreach (PivotTablePart part in worksheetPart.PivotTableParts) {
                        AddPartPayload(worksheetPart, part);
                    }
                }
                foreach (ChartsheetPart chartsheetPart in workbookPart.ChartsheetParts) {
                    AddDrawingRoots(chartsheetPart.DrawingsPart);
                }
                foreach (PivotTableCacheDefinitionPart part in workbookPart.PivotTableCacheDefinitionParts) {
                    AddPartPayload(workbookPart, part);
                    PivotTableCacheRecordsPart? records = part.PivotTableCacheRecordsPart;
                    if (records != null) AddPartPayload(part, records);
                }
                foreach (WorksheetPart worksheetPart in workbookPart.WorksheetParts) {
                    foreach (VmlDrawingPart part in worksheetPart.VmlDrawingParts) {
                        AddPartPayload(worksheetPart, part);
                    }
                }
                var relationshipBaselines = new Dictionary<OpenXmlPartContainer, HashSet<string>>();
                var pending = new Stack<OpenXmlPartContainer>();
                pending.Push(workbookPart);
                while (pending.Count > 0) {
                    OpenXmlPartContainer parent = pending.Pop();
                    if (relationshipBaselines.ContainsKey(parent)) continue;
                    IdPartPair[] parts = parent.Parts.ToArray();
                    relationshipBaselines[parent] = new HashSet<string>(parts.Select(pair => pair.RelationshipId), StringComparer.Ordinal);
                    foreach (IdPartPair pair in parts) pending.Push(pair.OpenXmlPart);
                }
                snapshot._restore.Add(() => {
                    foreach (KeyValuePair<OpenXmlPartContainer, HashSet<string>> baseline in relationshipBaselines) {
                        List<IdPartPair> addedParts;
                        try {
                            addedParts = baseline.Key.Parts
                                .Where(pair => !baseline.Value.Contains(pair.RelationshipId)).ToList();
                        } catch (InvalidOperationException) {
                            continue;
                        }
                        foreach (IdPartPair added in addedParts) {
                            baseline.Key.DeletePart(added.RelationshipId);
                        }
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
            foreach (Sheet element in WorkbookRoot.Sheets?.Elements<Sheet>() ?? Enumerable.Empty<Sheet>()) {
                if (element.Id?.Value is not string relationshipId
                    || WorkbookPartRoot.GetPartById(relationshipId) is not WorksheetPart part) continue;
                yield return ReferenceEquals(part, _worksheetPart) ? this
                    : new ExcelSheet(_excelDocument, _spreadSheetDocument, element, registerSheetWrapper: false);
            }
        }

        // Keep evidence attached to the cells actually written or independently qualified.
        // Structural edits move these nodes; adopting arbitrary current values would hide external edits.
        private static void RefreshDynamicSpillOwnershipAfterMutation(WorkbookPart workbook) {
            foreach (WorksheetPart part in workbook.WorksheetParts) {
                if (!DynamicSpillOwnership.ByPart.TryGetValue(part, out DynamicSpillOwnership? ownership)) continue;
                ownership.WriteIndexInitialized = false;
                var moved = new Dictionary<long, DynamicSpillCacheSnapshot>();
                if (!TryGetLoadedGrid(ExcelPartRef.FromSdk(part), out ExcelWorksheetGrid grid)) continue;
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

        private Dictionary<Uri, DynamicSpillOwnership> CaptureDynamicSpillMutationState(WorkbookPart workbook) {
            // Qualify untouched package caches before structural edits invalidate their baseline.
            // Reference rewrites can also affect arrays on other worksheets.
            foreach (ExcelSheet sheet in EnumerateDynamicSpillMutationSheets()) {
                sheet.CaptureOriginalDynamicSpillFingerprintIfSafe();
                if (DynamicSpillOwnership.ByPart.TryGetValue(sheet._worksheetPart, out DynamicSpillOwnership? original)
                    && original.OriginalFingerprint != null && !original.OriginalScanAttempted)
                    sheet.TryCaptureOriginalDynamicSpillCaches(sheet.BuildFixedArraySheetIndex());
            }
            var state = new Dictionary<Uri, DynamicSpillOwnership>();
            foreach (WorksheetPart part in workbook.WorksheetParts) {
                if (!DynamicSpillOwnership.ByPart.TryGetValue(part, out DynamicSpillOwnership? ownership)) continue;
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
                WorksheetPart part = sheet._worksheetPart;
                DynamicSpillOwnership.ByPart.Remove(part);
                if (!state.TryGetValue(part.Uri, out DynamicSpillOwnership? ownership)) continue;
                ExcelFormulaSheetModel model = sheet.FormulaModel;
                foreach (var entry in ownership.Cells) {
                    int row = (int)(entry.Key >> 15);
                    int column = (int)(entry.Key & 0x7FFF);
                    var cell = new ExcelFormulaCell(model.Find(row, column));
                    if (cell.Record != null && MatchesDynamicSpillSnapshot(cell, entry.Value)) entry.Value.SourceCell = cell;
                }
                DynamicSpillOwnership.ByPart.Add(part, ownership);
            }
        }
    }
}
