using System.Data;
using System.Globalization;
using System.ComponentModel;
using System.Text;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using SpreadsheetNamespaces = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private ExcelSheet? TryGetExistingSheet(string sheetName) {
            if (_deferredWorkbook is { } deferred) {
                // The deferred sheet list names the same worksheets, so a read selects one without opening the package.
                foreach (ExcelDeferredSheet entry in deferred.Sheets) {
                    if (string.Equals(entry.Name, sheetName, StringComparison.Ordinal)) return entry.IsWorksheet ? new ExcelSheet(this, entry) : null;
                }
                return null;
            }
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            OfficeXmlNode sheetElement = default;
            OfficeXmlNode sheets = RequireWorkbookElement(workbookPart).Child(SpreadsheetNamespaces.SpreadsheetML, "sheets");
            foreach (OfficeXmlNode candidate in sheets.Children(SpreadsheetNamespaces.SpreadsheetML, "sheet")) {
                if (string.Equals(candidate.Attribute("name"), sheetName, StringComparison.Ordinal)) {
                    sheetElement = candidate;
                    break;
                }
            }

            string? relationshipId = sheetElement.IsNone ? null : ReadSheetRelationshipId(sheetElement);
            if (relationshipId == null) {
                return null;
            }

            if (workbookPart.GetRequiredPartById(relationshipId).Kind != ExcelPartKind.Worksheet) {
                return null;
            }

            return new ExcelSheet(this, ExcelPartRef.WorkbookIfPresent(this), sheetElement);
        }

        /// <summary>The workbook element, which a workbook part must have.</summary>
        private static OfficeXmlNode RequireWorkbookElement(ExcelPartRef workbookPart) {
            OfficeXmlNode workbook = workbookPart.Root;
            return workbook.Is(SpreadsheetNamespaces.SpreadsheetML, "workbook")
                ? workbook
                : throw new InvalidOperationException("Workbook is null.");
        }

        private void ResetWorksheetForDirectDataSetMaterialization(ExcelSheet sheet) {
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(sheet);
            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table).ToList()) {
                OfficeXmlNode table = tablePart.Root;
                string? tableName = table.Is(SpreadsheetNamespaces.SpreadsheetML, "table") ? table.Attribute("name") : null;
                if (!string.IsNullOrWhiteSpace(tableName)) {
                    RemoveReservedTableName(tableName!);
                }

                InvalidateTableLayouts();
                worksheetPart.DeletePart(tablePart);
            }

            sheet.ResetToDefaultWorksheet();
        }

        private bool TryWriteDirectDataSetPackage(
            Stream destination,
            ExcelSaveOptions? options,
            bool updateDocumentState,
            CancellationToken ct,
            out string? skipReason) {
            skipReason = null;

            if (destination == null || !destination.CanWrite) {
                skipReason = "Destination stream must be writable.";
                return false;
            }

            if (options?.FastPackageWriter == false) {
                skipReason = "Fast package writer was disabled by save options.";
                return false;
            }

            if (options?.ValidatePackage == true) {
                skipReason = "Open XML validation requires the standard package finalization path.";
                return false;
            }

            if (options?.SafePreflight == true || options?.SafeRepairDefinedNames == true) {
                skipReason = "Save preflight options require the standard package finalization path.";
                return false;
            }

            if (HasCalculationSaveWork(options)) {
                skipReason = "Calculation save policy requires the standard package finalization path.";
                return false;
            }

            if (_packagePropertiesDirty) {
                skipReason = "Package properties changed.";
                return false;
            }

            if (RequireWorkbookElement(ExcelPartRef.Workbook(this)).Child(SpreadsheetNamespaces.SpreadsheetML, "definedNames")
                    .Child(SpreadsheetNamespaces.SpreadsheetML, "definedName").Exists) {
                skipReason = "Workbook defined names require the standard package finalization path.";
                return false;
            }

            bool pendingWritesRequireSavePreflight = _pendingDirectCellValueRequiresSavePreflight;
            if (HasPendingDirectCellValues && !TryPromotePendingDirectCellValueSheet()) {
                skipReason = "Pending cells need the extended package writer.";
                return false;
            }

            _requiresSavePreflight |= pendingWritesRequireSavePreflight;

            if (_requiresSavePreflight) {
                skipReason = "Save preflight is pending.";
                return false;
            }

            if (HasWorkbookContentOutsideDirectDataSetImport(allowSheets: true)) {
                skipReason = "Workbook-level metadata requires the standard package finalization path.";
                return false;
            }

            if (ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.Theme).Any(theme =>
                    theme.Parts.Any() || theme.HasExternalRelationships || theme.Hyperlinks().Any() ||
                    theme.HasDataPartReferences)) {
                skipReason = "Theme relationships require the extended package writer.";
                return false;
            }

            ApplySignatureMutationPolicy(options);

            DirectDataSetWorkbookModel packageModel;
            if (_materializedDirectDataSetFastSaveModel != null) {
                if (!CanWriteMaterializedDirectDataSetPackage(_materializedDirectDataSetFastSaveModel)) {
                    skipReason = "Materialized direct DataSet content requires the extended package writer.";
                    return false;
                }

                if (!TryRefreshMaterializedDirectDataSetFastSaveModel(out skipReason)) {
                    skipReason ??= "Materialized direct DataSet fast-save metadata could not be refreshed.";
                    return false;
                }

                packageModel = _materializedDirectDataSetFastSaveModel!;
            } else {
                var candidate = _directDataSetSaveCandidate;
                if (candidate == null || !candidate.IsValid) {
                    skipReason = "No valid direct DataSet save candidate is available.";
                    ClearDirectDataSetSaveCandidate();
                    return false;
                }

                if (!TryCreateDirectPackageModel(candidate.Model, out packageModel, out skipReason)) {
                    return false;
                }
            }

            if (ct.CanBeCanceled) {
                ct.ThrowIfCancellationRequested();
            }

            using Stream? boundedOrStagedPackage = CreateBoundedPackageWriteStream(destination, options, boundOutput: updateDocumentState);
            Stream writeTarget = boundedOrStagedPackage ?? destination;
            PrepareDestinationStreamForWrite(writeTarget);
            bool disableSharedStrings = packageModel.Sheets.Count == 1
                && !packageModel.Sheets[0].IncludeCellReferences;
            DirectDataSetWorkbookWriter.Write(writeTarget, packageModel, ct, GetWorkbookThemeXml(), disableSharedStrings, theme: _defaultFontTheme,
                allowBackgroundCompression: Execution.AllowsBackgroundProcessing);
            try { writeTarget.Flush(); } catch (NotSupportedException) { }
            if (boundedOrStagedPackage is FileStream stagedPackage) {
                CommitStagedPackageToStream(stagedPackage, destination, options, ct);
            } else if (destination.CanSeek) {
                destination.Seek(0, SeekOrigin.Begin);
            }
            (boundedOrStagedPackage as ExcelBoundedSeekableStream)?.Complete();

            if (updateDocumentState) {
                _packageDirty = false;
                _packagePropertiesDirty = false;
                _requiresSavePreflight = false;
                _unchangedPackageBytes = null;
                _packageContentTypesKnownNormalized = true;
                _simplePackageContentKnown = true;
            }

            return true;
        }

        private static string MarkupText(OfficeXmlNode element) => element.OuterXmlText();

        private static bool HasStyledColumn(OfficeXmlNode columns) {
            foreach (OfficeXmlNode column in columns.Children(SpreadsheetNamespaces.SpreadsheetML, "col")) {
                if (column.HasAttribute("style")) return true;
            }
            return false;
        }

        private bool CanWriteMaterializedDirectDataSetPackage(DirectDataSetWorkbookModel model) {
            for (int i = 0; i < model.Sheets.Count; i++) {
                var sheetModel = model.Sheets[i];
                if (!sheetModel.IncludeHeaderRow) {
                    return false;
                }

                ExcelSheet? sheet = TryGetExistingSheet(sheetModel.SheetName);
                // Checking for a drawing must not write the model's rows into the worksheet.
                if (sheet != null && sheet.WorksheetMetadataPart.Drawings.Exists) {
                    return false;
                }
            }

            return true;
        }

        private bool TryCreateDirectPackageModel(DirectDataSetWorkbookModel sourceModel, out DirectDataSetWorkbookModel model, out string? skipReason, bool allowDrawings = false) {
            DirectWorksheetMetadata?[]? metadata = null;
            for (int i = 0; i < sourceModel.Sheets.Count; i++) {
                var sheetModel = sourceModel.Sheets[i];
                if (!TryCaptureDirectWorksheetMetadata(sheetModel, out DirectWorksheetMetadata? sheetMetadata, out skipReason, allowDrawings)) {
                    model = sourceModel;
                    return false;
                }

                sheetMetadata = MergeDirectWorksheetMetadata(sheetModel.Metadata, sheetMetadata, replaceOverlayCells: true);
                // Clearing the last overlay leaves no metadata. Reusing the source model would restore the old value.
                if (sheetMetadata?.IsEmpty == false || sheetModel.Metadata != null) {
                    metadata ??= new DirectWorksheetMetadata?[sourceModel.Sheets.Count];
                    metadata[i] = sheetMetadata;
                }
            }

            model = metadata != null ? sourceModel.WithWorksheetMetadata(metadata) : sourceModel;
            skipReason = null;
            return true;
        }

        private bool TryRefreshMaterializedDirectDataSetFastSaveModel(out string? skipReason) {
            skipReason = null;
            var model = _materializedDirectDataSetFastSaveModel;
            if (model == null) {
                return true;
            }

            if (!TryCreateDirectPackageModel(model, out DirectDataSetWorkbookModel refreshedModel, out skipReason, allowDrawings: true)) {
                return false;
            }

            _materializedDirectDataSetFastSaveModel = refreshedModel;
            return true;
        }

        private static DirectWorksheetMetadata? MergeDirectWorksheetMetadata(DirectWorksheetMetadata? existing, DirectWorksheetMetadata? captured, bool replaceOverlayCells = false) {
            if (existing == null || existing.IsEmpty) {
                return NormalizeDirectWorksheetMetadata(captured);
            }

            if (captured == null || captured.IsEmpty) {
                if (replaceOverlayCells && existing.OverlayCells.Count > 0) {
                    return NormalizeDirectWorksheetMetadata(new DirectWorksheetMetadata(
                        existing.SheetPropertiesXml,
                        existing.SheetViewsXml,
                        existing.SheetFormatPropertiesXml,
                        existing.SheetProtectionXml,
                        existing.AutoFilterXml,
                        existing.ConditionalFormattingXml,
                        existing.DataValidationsXml,
                        existing.DrawingXml,
                        existing.PostDataValidationXml,
                        Array.Empty<DirectOverlayCell>(),
                        existing.Structure));
                }

                return NormalizeDirectWorksheetMetadata(existing);
            }

            IReadOnlyList<DirectOverlayCell> overlayCells = replaceOverlayCells
                ? captured.OverlayCells
                : CombineOverlayCells(existing.OverlayCells, captured.OverlayCells);
            return NormalizeDirectWorksheetMetadata(new DirectWorksheetMetadata(
                existing.SheetPropertiesXml ?? captured.SheetPropertiesXml,
                existing.SheetViewsXml ?? captured.SheetViewsXml,
                existing.SheetFormatPropertiesXml ?? captured.SheetFormatPropertiesXml,
                existing.SheetProtectionXml ?? captured.SheetProtectionXml,
                existing.AutoFilterXml ?? captured.AutoFilterXml,
                CombineMetadataXmlLists(existing.ConditionalFormattingXml, captured.ConditionalFormattingXml),
                existing.DataValidationsXml ?? captured.DataValidationsXml,
                existing.DrawingXml ?? captured.DrawingXml,
                CombineMetadataXmlLists(existing.PostDataValidationXml, captured.PostDataValidationXml),
                overlayCells,
                captured.Structure ?? existing.Structure));
        }

        private static DirectWorksheetMetadata? NormalizeDirectWorksheetMetadata(DirectWorksheetMetadata? metadata) {
            if (metadata == null) {
                return null;
            }

            IReadOnlyList<DirectOverlayCell> overlayCells = metadata.OverlayCells;
            if (overlayCells.Count > 0) {
                List<DirectOverlayCell>? retainedOverlayCells = null;
                for (int i = 0; i < overlayCells.Count; i++) {
                    if (overlayCells[i].IsDeleted) {
                        retainedOverlayCells ??= new List<DirectOverlayCell>(overlayCells.Count);
                        for (int previous = 0; previous < i; previous++) {
                            retainedOverlayCells.Add(overlayCells[previous]);
                        }

                        continue;
                    }

                    retainedOverlayCells?.Add(overlayCells[i]);
                }

                if (retainedOverlayCells != null) {
                    metadata = new DirectWorksheetMetadata(
                        metadata.SheetPropertiesXml,
                        metadata.SheetViewsXml,
                        metadata.SheetFormatPropertiesXml,
                        metadata.SheetProtectionXml,
                        metadata.AutoFilterXml,
                        metadata.ConditionalFormattingXml,
                        metadata.DataValidationsXml,
                        metadata.DrawingXml,
                        metadata.PostDataValidationXml,
                        retainedOverlayCells.Count == 0 ? Array.Empty<DirectOverlayCell>() : retainedOverlayCells.ToArray(),
                        metadata.Structure);
                }
            }

            return metadata.IsEmpty ? null : metadata;
        }

        private static IReadOnlyList<string> CombineMetadataXmlLists(IReadOnlyList<string> first, IReadOnlyList<string> second) {
            if (first.Count == 0) return second;
            if (second.Count == 0) return first;

            var seen = new HashSet<string>(StringComparer.Ordinal);
            var combined = new List<string>(first.Count + second.Count);
            for (int i = 0; i < first.Count; i++) {
                if (seen.Add(first[i])) {
                    combined.Add(first[i]);
                }
            }

            for (int i = 0; i < second.Count; i++) {
                if (seen.Add(second[i])) {
                    combined.Add(second[i]);
                }
            }

            return combined;
        }

        private static IReadOnlyList<DirectOverlayCell> CombineOverlayCells(IReadOnlyList<DirectOverlayCell> first, IReadOnlyList<DirectOverlayCell> second) {
            if (first.Count == 0) return second;
            if (second.Count == 0) return first;

            var combined = new Dictionary<(int Row, int Column), DirectOverlayCell>();
            for (int i = 0; i < first.Count; i++) {
                combined[(first[i].Row, first[i].Column)] = first[i];
            }

            for (int i = 0; i < second.Count; i++) {
                combined[(second[i].Row, second[i].Column)] = second[i];
            }

            return combined.Values
                .Where(static cell => !cell.IsDeleted)
                .OrderBy(cell => cell.Row)
                .ThenBy(cell => cell.Column)
                .ToArray();
        }

        private bool TryCaptureDirectWorksheetMetadata(
            DirectDataSetSheetModel sheetModel,
            out DirectWorksheetMetadata? metadata,
            out string? skipReason,
            bool allowDrawings = false,
            bool allowUnsupportedOverlayStyles = false,
            ExcelSheet? metadataSourceOverride = null) {
            metadata = null;
            skipReason = null;

            ExcelSheet? sheet = null;
            if (metadataSourceOverride != null
                && ReferenceEquals(metadataSourceOverride.Document, this)
                && string.Equals(metadataSourceOverride.Name, sheetModel.SheetName, StringComparison.Ordinal)) {
                sheet = metadataSourceOverride;
            }

            var metadataSourceSheet = _directDataSetMetadataSourceSheet;
            if (sheet == null
                && metadataSourceSheet != null
                && ReferenceEquals(metadataSourceSheet.Document, this)
                && string.Equals(metadataSourceSheet.Name, sheetModel.SheetName, StringComparison.Ordinal)) {
                sheet = metadataSourceSheet;
            }

            sheet ??= TryGetExistingSheet(sheetModel.SheetName);
            if (sheet == null) {
                return true;
            }

            ExcelPartRef worksheetPart = sheet.WorksheetMetadataPart;
            if (worksheetPart.Drawings.Exists && !allowDrawings) {
                skipReason = "Worksheet contains drawings.";
                return false;
            }

            bool bufferedSheet = sheetModel.Table.CellValueBuffer != null;
            bool allowWorksheetParts = bufferedSheet && allowDrawings;
            if (worksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists && !allowWorksheetParts) {
                skipReason = "Worksheet contains comments.";
                return false;
            }

            if (worksheetPart.HasExternalRelationships) {
                skipReason = "Worksheet contains external relationships.";
                return false;
            }

            if (worksheetPart.Hyperlinks().Any() && !allowWorksheetParts) {
                skipReason = "Worksheet contains hyperlink relationships.";
                return false;
            }

            foreach (ExcelPartRef tableDefinitionPart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                if (allowWorksheetParts) {
                    break;
                }

                if (!sheetModel.HasTable) {
                    skipReason = "Worksheet contains table metadata outside the direct table model.";
                    return false;
                }

                OfficeXmlNode table = tableDefinitionPart.Root;
                OfficeXmlNode tableAutoFilter = table.Is(SpreadsheetNamespaces.SpreadsheetML, "table")
                    ? table.Child(SpreadsheetNamespaces.SpreadsheetML, "autoFilter")
                    : default;
                if (tableAutoFilter.Exists && tableAutoFilter.FirstChild.Exists) {
                    skipReason = "Worksheet contains table AutoFilter criteria outside the direct table model.";
                    return false;
                }
            }

            OfficeXmlNode worksheet = worksheetPart.Root;
            if (!worksheet.Is(SpreadsheetNamespaces.SpreadsheetML, "worksheet")) {
                return true;
            }

            string? sheetPropertiesXml = null;
            string? sheetViewsXml = null;
            string? sheetFormatPropertiesXml = null;
            string? sheetProtectionXml = null;
            string? autoFilterXml = null;
            string? dataValidationsXml = null;
            string? drawingXml = null;
            string? columnsXml = null;
            string? mergeCellsXml = null;
            string? hyperlinksXml = null;
            string? legacyDrawingXml = null;
            string? tablePartsXml = null;
            IReadOnlyDictionary<int, string>? rowAttributes = null;
            IReadOnlyList<DirectOverlayCell> overlayCells = Array.Empty<DirectOverlayCell>();
            List<string>? conditionalFormattingXml = null;
            List<string>? postDataValidationXml = null;
            for (OfficeXmlNode child = worksheet.FirstChild; child.Exists; child = child.NextSibling) {
                string? name = child.NamespaceId == SpreadsheetNamespaces.SpreadsheetML ? child.LocalName : null;
                switch (name) {
                    case "sheetPr" when sheetPropertiesXml == null:
                        sheetPropertiesXml = MarkupText(child);
                        break;
                    case "dimension":
                        break;
                    case "sheetData":
                        ExcelWorksheetGrid sheetData = sheet.GetOrCreateSheetData();
                        rowAttributes = bufferedSheet ? CaptureDirectRowAttributes(sheetData) : null;
                        if (!TryCaptureDirectWorksheetOverlayCells(sheet, sheetModel, sheetData, ReadWorkbookStyles(ExcelPartRef.WorkbookIfPresent(this)), allowUnsupportedOverlayStyles, out overlayCells, out skipReason)) {
                            return false;
                        }
                        break;
                    case "sheetViews" when sheetViewsXml == null:
                        sheetViewsXml = MarkupText(child);
                        break;
                    case "sheetFormatPr" when sheetFormatPropertiesXml == null:
                        sheetFormatPropertiesXml = MarkupText(child);
                        break;
                    case "sheetProtection" when sheetProtectionXml == null:
                        sheetProtectionXml = MarkupText(child);
                        break;
                    case "cols" when sheetModel.ColumnWidths is { Length: > 0 }:
                        break;
                    case "cols" when !bufferedSheet && sheet.HasOnlyDateWidths(child):
                        break;
                    case "cols" when bufferedSheet && !HasStyledColumn(child):
                        columnsXml = MarkupText(child);
                        break;
                    case "mergeCells" when bufferedSheet:
                        mergeCellsXml = MarkupText(child);
                        break;
                    case "hyperlinks" when allowWorksheetParts:
                        hyperlinksXml = MarkupText(child);
                        break;
                    case "legacyDrawing" when allowWorksheetParts:
                        legacyDrawingXml = MarkupText(child);
                        break;
                    case "cols":
                        skipReason = "Worksheet contains column metadata outside the direct DataSet column width model.";
                        return false;
                    case "autoFilter" when autoFilterXml == null:
                        autoFilterXml = MarkupText(child);
                        break;
                    case "conditionalFormatting" when !bufferedSheet || allowWorksheetParts:
                        conditionalFormattingXml ??= new List<string>();
                        conditionalFormattingXml.Add(MarkupText(child));
                        break;
                    case "dataValidations" when dataValidationsXml == null:
                        dataValidationsXml = MarkupText(child);
                        break;
                    case "printOptions":
                    case "pageMargins":
                    case "pageSetup":
                    case "headerFooter":
                    case "rowBreaks":
                    case "colBreaks":
                    case "cellWatches":
                    case "ignoredErrors":
                        postDataValidationXml ??= new List<string>();
                        postDataValidationXml.Add(MarkupText(child));
                        break;
                    case "drawing" when allowDrawings && drawingXml == null:
                        drawingXml = MarkupText(child);
                        break;
                    case "tableParts" when sheetModel.HasTable:
                        break;
                    case "tableParts" when allowWorksheetParts:
                        tablePartsXml = MarkupText(child);
                        break;
                    default:
                        skipReason = "Worksheet contains unsupported element '" + child.LocalName + "' for the direct DataSet package writer.";
                        return false;
                }
            }

            if (sheetPropertiesXml == null
                && sheetViewsXml == null
                && sheetFormatPropertiesXml == null
                && sheetProtectionXml == null
                && autoFilterXml == null
                && dataValidationsXml == null
                && drawingXml == null
                && columnsXml == null
                && mergeCellsXml == null
                && hyperlinksXml == null
                && legacyDrawingXml == null
                && rowAttributes == null
                && tablePartsXml == null
                && overlayCells.Count == 0
                && (conditionalFormattingXml == null || conditionalFormattingXml.Count == 0)
                && (postDataValidationXml == null || postDataValidationXml.Count == 0)) {
                return true;
            }

            metadata = new DirectWorksheetMetadata(
                sheetPropertiesXml,
                sheetViewsXml,
                sheetFormatPropertiesXml,
                sheetProtectionXml,
                autoFilterXml,
                conditionalFormattingXml?.ToArray() ?? Array.Empty<string>(),
                dataValidationsXml,
                drawingXml,
                postDataValidationXml?.ToArray() ?? Array.Empty<string>(),
                overlayCells,
                columnsXml == null && mergeCellsXml == null && hyperlinksXml == null && legacyDrawingXml == null && tablePartsXml == null && rowAttributes == null
                    ? null
                    : new DirectWorksheetStructure(columnsXml, mergeCellsXml, hyperlinksXml, legacyDrawingXml, tablePartsXml, rowAttributes));
            return true;
        }

        private static IReadOnlyDictionary<int, string>? CaptureDirectRowAttributes(ExcelWorksheetGrid sheetData) {
            Dictionary<int, string>? rows = null;
            foreach (ExcelGridRow row in sheetData.Rows) {
                string? text = null;
                foreach (var attribute in row.Markup.Attributes()) {
                    if (attribute.LocalName != "r" && attribute.LocalName != "spans") {
                        text += " " + attribute.LocalName + "=\"" + EscapeXmlAttribute(attribute.Value ?? string.Empty) + "\"";
                    }
                }

                if (text != null && row.RowIndex is uint rowIndex) {
                    (rows ??= new Dictionary<int, string>())[(int)rowIndex] = text;
                }
            }

            return rows;
        }

        private static bool TryCaptureDirectWorksheetOverlayCells(
            ExcelSheet sheet,
            DirectDataSetSheetModel sheetModel,
            ExcelWorksheetGrid sheetData,
            OfficeXmlNode stylesheet,
            bool allowUnsupportedOverlayStyles,
            out IReadOnlyList<DirectOverlayCell> overlayCells,
            out string? skipReason) {
            overlayCells = Array.Empty<DirectOverlayCell>();
            skipReason = null;
            int directLastRow = sheetModel.Table.RowCount + (sheetModel.IncludeHeaderRow ? 1 : 0);
            List<DirectOverlayCell>? cells = null;
            Dictionary<uint, DirectOverlayStyleResolution>? styleResolutionCache = null;
            int nextRowIndex = 1;
            foreach (var row in sheetData.Rows) {
                int rowIndex = row.RowIndex is uint explicitRow ? checked((int)explicitRow) : nextRowIndex;
                nextRowIndex = checked(rowIndex + 1);
                int nextColumnIndex = 1;
                foreach (var cell in row.Cells()) {
                    if (!TryGetCellCoordinates(cell, rowIndex, nextColumnIndex, out int cellRow, out int cellColumn)) {
                        continue;
                    }

                    nextColumnIndex = checked(cellColumn + 1);
                    if (cellColumn <= 0 || (cellRow <= directLastRow && cellColumn <= sheetModel.Table.ColumnCount)) {
                        continue;
                    }

                    object? value = ReadDirectOverlayCellValue(sheet, cell);
                    if (value == null || value == DBNull.Value) {
                        cells ??= new List<DirectOverlayCell>();
                        cells.Add(new DirectOverlayCell(cellRow, cellColumn, null, null, null, isDeleted: true));
                        continue;
                    }

                    if (!TryResolveDirectOverlayNumberFormat(stylesheet, cell, allowUnsupportedOverlayStyles, ref styleResolutionCache, out string? numberFormat)) {
                        skipReason = "Worksheet contains overlay cell style metadata outside the direct DataSet style model.";
                        return false;
                    }

                    cells ??= new List<DirectOverlayCell>();
                    cells.Add(new DirectOverlayCell(cellRow, cellColumn, value, cell.StyleIndex, numberFormat));
                }
            }

            overlayCells = cells ?? (IReadOnlyList<DirectOverlayCell>)Array.Empty<DirectOverlayCell>();
            return true;
        }

        private static bool TryResolveDirectOverlayNumberFormat(
            OfficeXmlNode stylesheet,
            ExcelGridCell cell,
            bool allowUnsupportedOverlayStyles,
            ref Dictionary<uint, DirectOverlayStyleResolution>? styleResolutionCache,
            out string? numberFormat) {
            numberFormat = null;
            if (cell.StyleIndex is not uint styleIndex) {
                return true;
            }

            styleResolutionCache ??= new Dictionary<uint, DirectOverlayStyleResolution>();
            if (!styleResolutionCache.TryGetValue(styleIndex, out var resolution)) {
                bool supported = TryResolveDirectOverlayStyle(stylesheet, styleIndex, allowUnsupportedOverlayStyles, out string? resolvedNumberFormat);
                resolution = new DirectOverlayStyleResolution(supported, resolvedNumberFormat);
                styleResolutionCache.Add(styleIndex, resolution);
            }

            numberFormat = resolution.NumberFormat;
            return resolution.Supported;
        }

        private static bool TryResolveDirectOverlayStyle(OfficeXmlNode stylesheet, uint styleIndex, bool allowUnsupportedOverlayStyles, out string? numberFormat) {
            numberFormat = null;
            if (styleIndex == 0U) {
                return true;
            }

            if (stylesheet.IsNone) return false;

            OfficeXmlNode cellFormat = ExcelStylesheet.StyleEntry(stylesheet, "cellXfs", "xf", styleIndex);
            if (cellFormat.IsNone || HasUnsupportedDirectOverlayStyle(cellFormat)) return allowUnsupportedOverlayStyles;

            if (cellFormat.UInt32Attribute("numFmtId") is not uint numberFormatId || numberFormatId == 0U) return true;
            numberFormat = ExcelStylesheet.NumberFormatCode(stylesheet, numberFormatId);
            return numberFormat != null;
        }

        private static bool HasUnsupportedDirectOverlayStyle(OfficeXmlNode cellFormat) =>
            (cellFormat.UInt32Attribute("fontId") ?? 0U) != 0U
            || (cellFormat.UInt32Attribute("fillId") ?? 0U) != 0U
            || (cellFormat.UInt32Attribute("borderId") ?? 0U) != 0U
            || cellFormat.BooleanAttribute("applyFont") == true
            || cellFormat.BooleanAttribute("applyFill") == true
            || cellFormat.BooleanAttribute("applyBorder") == true
            || cellFormat.BooleanAttribute("applyAlignment") == true
            || cellFormat.BooleanAttribute("applyProtection") == true
            || cellFormat.BooleanAttribute("quotePrefix") == true
            || cellFormat.BooleanAttribute("pivotButton") == true
            || ExcelStylesheet.StyleCollection(cellFormat, "alignment").Exists
            || ExcelStylesheet.StyleCollection(cellFormat, "protection").Exists;

        private static bool TryGetCellCoordinates(ExcelGridCell cell, int fallbackRow, int fallbackColumn, out int row, out int column) {
            row = 0;
            column = 0;
            string? reference = cell.Reference;
            if (!string.IsNullOrWhiteSpace(reference)) {
                try {
                    (row, column) = ExcelA1.ParseCellRef(reference!);
                    return row > 0 && column > 0;
                } catch {
                    return false;
                }
            }

            row = fallbackRow;
            column = fallbackColumn;
            return row > 0 && column > 0;
        }

        private static object? ReadDirectOverlayCellValue(ExcelSheet sheet, ExcelGridCell cell) {
            if (cell.CellFormula != null) {
                return new DirectFormulaCellValue(cell.CellFormula.Text ?? string.Empty, Utf8NoBom.GetString(cell.CellFormula.Markup.OuterXmlPreservingMarkup()), cell.ValueText);
            }

            string? text = cell.ValueText;
            var dataType = cell.ValueType;
            if (dataType == ExcelCellValueType.Boolean) {
                return string.Equals(text, "1", StringComparison.Ordinal)
                       || string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);
            }

            if (dataType == null || dataType == ExcelCellValueType.Number) {
                if (!string.IsNullOrWhiteSpace(text)) {
                    return new DirectTypedCellValue(cell.ValueType?.ToOpenXmlToken() ?? "n", text);
                }

                return text;
            }

            if (dataType == ExcelCellValueType.Error || dataType == ExcelCellValueType.Date || dataType == ExcelCellValueType.InlineString) {
                string dataTypeText = cell.ValueType?.ToOpenXmlToken()
                                      ?? (dataType == ExcelCellValueType.Error
                                          ? "e"
                                          : dataType == ExcelCellValueType.Date
                                              ? "d"
                                              : "inlineStr");
                string? inlineXml = cell.InlineString.Exists
                    ? Utf8NoBom.GetString(cell.InlineString.OuterXmlPreservingMarkup()) : null;
                return new DirectTypedCellValue(dataTypeText, text, inlineXml);
            }

            return sheet.GetCellText(cell);
        }

        private bool TrySaveDirectDataSetPackageToFile(string targetPath, ExcelSaveOptions? options, CancellationToken ct, out string? skipReason) {
            skipReason = null;
            string temporaryPath = string.Empty;
            byte[]? packageBytes = null;

            try {
                using (var fs = CreateTemporarySaveFile(targetPath, FileOptions.None, out temporaryPath)) {
                    if (!TryWriteDirectDataSetPackage(fs, options, updateDocumentState: false, ct, out skipReason)) {
                        return false;
                    }
                }

                ThrowIfPackageMaterializationExceedsLimit(new FileInfo(temporaryPath).Length, options);
                packageBytes = File.ReadAllBytes(temporaryPath);

                ClosePackageForReload();
                ReplaceTargetFile(temporaryPath, targetPath, options);
                temporaryPath = string.Empty;
                ClearDirectDataSetSaveCandidate();
                ReloadFromBytes(packageBytes, simplePackageContentKnown: true);

                FilePath = targetPath;
                LastSaveDiagnostics = ExcelSaveDiagnostics.DirectDataSetPackage();
                return true;
            } catch (OperationCanceledException) {
                throw;
            } catch (OfficeLimitExceededException ex) when (IsPackageMaterializationLimitException(ex)) {
                throw;
            } catch (Exception ex) {
                if (packageBytes != null) {
                    RestoreFailedFileSave(packageBytes, ex, clearDirectDataSetCandidate: true);
                    throw;
                }

                skipReason = "Direct DataSet package writer failed: " + ex.Message;
                return false;
            } finally {
                DeleteFileIfExists(temporaryPath);
            }
        }

        /// <summary>
        /// Writes the package of a new workbook whose only worksheet holds plain values recorded on the empty sheet, with
        /// the tabular writer a new workbook's cell buffer saves through. Returns false, having written nothing, for any
        /// other workbook: more sheets, styles, fewer cells than the buffer's direct save takes, or a sheet already saved.
        /// </summary>
        private bool TryCreateTabularPackageBytes((ExcelSheet Sheet, ExcelDeferredCellStore Store)[] edits, long? limit, out ExcelFinishedPackage? package) {
            package = null;
            ExcelDeferredWorkbook workbook = _deferredWorkbook!;
            if (!_deferredCreated || _ownedWorkbookNeedsPartPreservation || edits.Length != 1 || workbook.Sheets.Count != 1 || !workbook.Sheets[0].IsWorksheet) return false;
            // The tabular writer declares an XLSX workbook; templates, macro-enabled workbooks and add-ins keep their own
            // type through the owned save.
            if (!string.Equals(ReadDeferredMainContentType(), CreatedMainContentType(ExcelDocumentType.Workbook), StringComparison.OrdinalIgnoreCase)) return false;
            (ExcelSheet sheet, ExcelDeferredCellStore store) = edits[0];
            ExcelDeferredSheet entry = workbook.Sheets[0];
            if (!ReferenceEquals(sheet.DeferredEntry, entry) || store.Count < ExcelSheet.PendingDirectCellValueMinimumCellCount) return false;
            if (!entry.IsNewSheet) return false;

            // A new sheet's values stay in the buffer while they arrive row by row; anything else opened the model.
            if (store.Tabular is not { } cellsToWrite) return false;

            var model = DirectDataSetWorkbookModel.CreateSingle(entry.Name, "Cells", tableName: null, cellsToWrite.TabularRange,
                DirectDataSetTableModel.FromCellValueBuffer(cellsToWrite), createTable: false, ExcelTableStyle.TableStyleMedium2,
                includeHeaderRow: false, includeAutoFilter: false, autoFit: false, EffectiveDateTimeOffsetWriteStrategy, CancellationToken.None,
                useCellValueNumberFormats: true, DateSystem, omitBlankCells: true);
            bool disableSharedStrings = !model.Sheets[0].IncludeCellReferences;
            // The theme the workbook holds now, which ApplyTheme or SetWorkbookThemeXml may have replaced since it was created.
            if (!TryReadDeferredThemeXml(out string? themeXml) || themeXml == null) return false;
            var output = new LimitedMemoryStream(64 * 1024, limit);
            try {
                DirectDataSetWorkbookWriter.Write(output, model, CancellationToken.None, themeXml,
                    disableSharedStrings, theme: _defaultFontTheme, allowBackgroundCompression: Execution.AllowsBackgroundProcessing);
            } catch {
                output.Dispose();
                throw;
            }
            package = new ExcelFinishedPackage(output);
            return true;
        }
    }
}
