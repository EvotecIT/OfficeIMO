using System.Globalization;
using System.Reflection;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal ExcelSheet CopyTemplateWorksheet(string sheetName) {
            ExcelSheet target = _excelDocument.AddSheet(sheetName, ExcelSheetNameValidationMode.Sanitize);
            Worksheet worksheet = (Worksheet)WorksheetRoot.CloneNode(true);
            _excelDocument.CarryDefaultWidthColumns(_excelDocument, WorksheetRoot, worksheet);
            RemoveRelationshipBackedTemplateCopyElements(worksheet);
            target.WorksheetRoot = worksheet;
            target.AttachWorksheetGrid(GetOrCreateSheetData().Clone());
            RewriteTemplateWorksheetLocalReferences(target.WorksheetMetadataRoot, target.GetOrCreateSheetData(), Name, target.Name);
            CopyTemplateWorksheetTableParts(target);
            CopyTemplateWorksheetHyperlinks(target);
            CopyTemplateWorksheetDrawings(target);
            CopyTemplateWorksheetComments(target);
            CopyTemplateWorksheetScopedDefinedNames(target);
            var workbookDefinedNameMap = CopyTemplateWorksheetWorkbookScopedDefinedNames(target);
            RewriteTemplateWorkbookDefinedNameReferences(target, workbookDefinedNameMap);
            target.SaveWorksheetMetadata();
            target._sheetDataCache = null;
            target._lastAccessedRow = null;
            target._lastAccessedRowIndex = 0;
            target._lastAccessedCell = null;
            target._lastAccessedCellRowIndex = 0;
            target._lastAccessedCellColumnIndex = 0;
            target.ClearHeaderCache();
            target.MarkRequiresSavePreparation();
            return target;
        }

        private static void RewriteTemplateWorksheetLocalReferences(OfficeXmlNode worksheet, ExcelWorksheetGrid grid, string sourceSheetName, string targetSheetName) {
            if (string.Equals(sourceSheetName, targetSheetName, StringComparison.Ordinal)) return;

            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(grid)) {
                RewriteTemplateFormulaText(formula.Markup, sourceSheetName, targetSheetName);
            }

            foreach (OfficeXmlNode formula in ReadTemplateWorksheetFormulas(worksheet)) {
                RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
            }

            foreach (OfficeXmlNode hyperlink in worksheet.ContentDescendants(WorksheetMarkup, "hyperlink")) {
                string? location = hyperlink.Attribute("location");
                if (string.IsNullOrEmpty(location)) continue;
                string updated = ExcelDocument.ReplaceSheetNameReferences(location!, sourceSheetName, targetSheetName);
                if (!string.Equals(updated, location, StringComparison.Ordinal)) hyperlink.SetAttribute("location", updated);
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadTemplateWorksheetFormulas(OfficeXmlNode root) {
            OfficeXmlNode node = root.FirstChild;
            while (node.Exists) {
                bool extension = node.IsExtensionMarkup();
                if (!extension && (
                        node.NamespaceId == WorksheetMarkup && node.LocalName is "f" or "formula" or "formula1" or "formula2"
                        || node.Is(ExcelFormulaNamespace, "f"))) yield return node;

                OfficeXmlNode next = extension ? default : node.FirstChild;
                if (next.IsNone) {
                    for (OfficeXmlNode ancestor = node; ancestor.Exists && ancestor != root; ancestor = ancestor.Parent) {
                        next = ancestor.NextSibling;
                        if (next.Exists) break;
                    }
                }
                node = next;
            }

            if (!root.Is(WorksheetMarkup, "worksheet")) yield break;
            foreach (OfficeXmlNode formula in ReadWorksheetExtensionFormulas(root)) yield return formula;
        }

        internal static IEnumerable<OfficeXmlNode> ReadWorksheetExtensionFormulas(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                OfficeXmlNode dateRange = group.Child(ExcelFormulaNamespace, "f");
                if (dateRange.Exists) yield return dateRange;
                foreach (OfficeXmlNode sparkline in FindSparklines(group)) {
                    OfficeXmlNode formula = sparkline.Child(ExcelFormulaNamespace, "f");
                    if (formula.Exists) yield return formula;
                }
            }

            foreach (OfficeXmlNode extension in worksheet.Child(WorksheetMarkup, "extLst").Children(WorksheetMarkup, "ext")) {
                string? uri = extension.Attribute("uri");
                if (string.Equals(uri, Validation2010Extension, StringComparison.OrdinalIgnoreCase)) {
                    foreach (OfficeXmlNode validation in extension.Child(Spreadsheet2010Namespace, "dataValidations").Children()) {
                        if (!validation.Is(Spreadsheet2010Namespace, "dataValidation")) continue;
                        OfficeXmlNode first = validation.Child(Spreadsheet2010Namespace, "formula1").Child(ExcelFormulaNamespace, "f");
                        OfficeXmlNode second = validation.Child(Spreadsheet2010Namespace, "formula2").Child(ExcelFormulaNamespace, "f");
                        if (first.Exists) yield return first;
                        if (second.Exists) yield return second;
                    }
                } else if (string.Equals(uri, Office2010ConditionalFormattingExtensionUri, StringComparison.OrdinalIgnoreCase)) {
                    foreach (OfficeXmlNode formatting in extension.Child(Spreadsheet2010Namespace, "conditionalFormattings").Children()) {
                        if (!formatting.Is(Spreadsheet2010Namespace, "conditionalFormatting")) continue;
                        foreach (OfficeXmlNode rule in formatting.Children()) {
                            if (!rule.Is(Spreadsheet2010Namespace, "cfRule")) continue;
                            foreach (OfficeXmlNode formula in ReadTemplateConditionalFormattingFormulas(rule)) yield return formula;
                        }
                    }
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadTemplateConditionalFormattingFormulas(OfficeXmlNode rule) {
            foreach (OfficeXmlNode child in rule.Children()) {
                if (child.Is(ExcelFormulaNamespace, "f")) {
                    yield return child;
                } else if (child.NamespaceUri == Spreadsheet2010Namespace && child.LocalName is "colorScale" or "dataBar" or "iconSet") {
                    foreach (OfficeXmlNode threshold in child.Children()) {
                        if (!threshold.Is(Spreadsheet2010Namespace, "cfvo")) continue;
                        OfficeXmlNode formula = threshold.Child(ExcelFormulaNamespace, "f");
                        if (formula.Exists) yield return formula;
                    }
                }
            }
        }

        private static void RewriteTemplateTableLocalReferences(OfficeXmlNode table, string sourceSheetName, string targetSheetName) {
            if (string.Equals(sourceSheetName, targetSheetName, StringComparison.Ordinal)) return;

            foreach (OfficeXmlNode formula in table.ContentDescendants(WorksheetMarkup, "calculatedColumnFormula")) {
                RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
            }
            foreach (OfficeXmlNode formula in table.ContentDescendants(WorksheetMarkup, "totalsRowFormula")) {
                RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
            }
        }

        private static void RewriteTemplateFormulaText(OfficeXmlNode formula, string sourceSheetName, string targetSheetName) {
            string text = formula.InnerText;
            if (text.Length == 0) return;
            string updated = ExcelDocument.ReplaceSheetNameReferences(text, sourceSheetName, targetSheetName);
            if (!string.Equals(updated, text, StringComparison.Ordinal)) formula.SetInnerText(updated);
        }

        private void CopyTemplateWorksheetScopedDefinedNames(ExcelSheet target) {
            DefinedNames? definedNames = WorkbookRoot.DefinedNames;
            if (definedNames == null) {
                return;
            }

            ushort sourceSheetPosition = GetTemplateSheetPositionIndex(Name);
            ushort targetSheetPosition = GetTemplateSheetPositionIndex(target.Name);
            var sourceNames = definedNames.Elements<DefinedName>()
                .Where(name => name.LocalSheetId != null && name.LocalSheetId.Value == sourceSheetPosition)
                .ToList();
            if (sourceNames.Count == 0) {
                return;
            }

            foreach (DefinedName sourceName in sourceNames) {
                string? definedName = sourceName.Name?.Value;
                if (string.IsNullOrWhiteSpace(definedName)) {
                    continue;
                }

                foreach (DefinedName existing in definedNames.Elements<DefinedName>()
                    .Where(name => name.LocalSheetId != null
                        && name.LocalSheetId.Value == targetSheetPosition
                        && string.Equals(name.Name?.Value, definedName, StringComparison.OrdinalIgnoreCase))
                    .ToList()) {
                    existing.Remove();
                }

                var clone = (DefinedName)sourceName.CloneNode(true);
                clone.LocalSheetId = targetSheetPosition;
                if (!string.IsNullOrEmpty(clone.Text)) {
                    clone.Text = ExcelDocument.ReplaceSheetNameReferences(clone.Text!, Name, target.Name);
                }

                definedNames.Append(clone);
            }

            WorkbookRoot.Save();
        }

        private Dictionary<string, string> CopyTemplateWorksheetWorkbookScopedDefinedNames(ExcelSheet target) {
            var copiedNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            DefinedNames? definedNames = WorkbookRoot.DefinedNames;
            if (definedNames == null) {
                return copiedNames;
            }

            var existingNames = new HashSet<string>(definedNames.Elements<DefinedName>()
                .Where(name => name.LocalSheetId == null && !string.IsNullOrWhiteSpace(name.Name?.Value))
                .Select(name => name.Name!.Value!), StringComparer.OrdinalIgnoreCase);
            var sourceNames = definedNames.Elements<DefinedName>()
                .Where(name => name.LocalSheetId == null
                    && !IsTemplateBuiltInDefinedName(name.Name?.Value)
                    && !string.IsNullOrWhiteSpace(name.Name?.Value)
                    && DefinedNameReferencesTemplateSheet(name.Text, Name, target.Name))
                .ToList();
            if (sourceNames.Count == 0) {
                return copiedNames;
            }

            foreach (DefinedName sourceName in sourceNames) {
                string sourceDefinedName = sourceName.Name!.Value!;
                string targetDefinedName = CreateTemplateWorkbookDefinedName(sourceDefinedName, target.Name, existingNames);
                existingNames.Add(targetDefinedName);

                var clone = (DefinedName)sourceName.CloneNode(true);
                clone.Name = targetDefinedName;
                clone.LocalSheetId = null;
                if (!string.IsNullOrEmpty(clone.Text)) {
                    clone.Text = ExcelDocument.ReplaceSheetNameReferences(clone.Text!, Name, target.Name);
                }

                definedNames.Append(clone);
                copiedNames[sourceDefinedName] = targetDefinedName;
            }

            WorkbookRoot.Save();
            return copiedNames;
        }

        private static bool DefinedNameReferencesTemplateSheet(string? reference, string sourceSheetName, string targetSheetName) {
            if (string.IsNullOrWhiteSpace(reference)) {
                return false;
            }

            string updated = ExcelDocument.ReplaceSheetNameReferences(reference!, sourceSheetName, targetSheetName);
            return !string.Equals(updated, reference, StringComparison.Ordinal);
        }

        private static bool IsTemplateBuiltInDefinedName(string? name) {
            return !string.IsNullOrWhiteSpace(name)
                && name!.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);
        }

        private static string CreateTemplateWorkbookDefinedName(string sourceDefinedName, string targetSheetName, ISet<string> existingNames) {
            string baseName = Regex.Replace(sourceDefinedName + "_" + targetSheetName, @"[^A-Za-z0-9_\.]", "_");
            if (string.IsNullOrWhiteSpace(baseName) || (!char.IsLetter(baseName[0]) && baseName[0] != '_' && baseName[0] != '\\')) {
                baseName = "_" + baseName;
            }

            if (baseName.Length > 240) {
                baseName = baseName.Substring(0, 240);
            }

            string candidate = baseName;
            int suffix = 2;
            while (existingNames.Contains(candidate)) {
                string suffixText = "_" + suffix.ToString(CultureInfo.InvariantCulture);
                int maxBaseLength = Math.Max(1, 255 - suffixText.Length);
                candidate = (baseName.Length > maxBaseLength ? baseName.Substring(0, maxBaseLength) : baseName) + suffixText;
                suffix++;
            }

            return candidate;
        }

        private static void RewriteTemplateWorkbookDefinedNameReferences(ExcelSheet target, IReadOnlyDictionary<string, string> definedNameMap) {
            if (definedNameMap.Count == 0) {
                return;
            }

            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(target.GetOrCreateSheetData())) {
                RewriteDefinedNameFormulaText(formula.Markup, definedNameMap);
            }
            RewriteDefinedNameReferences(target.WorksheetMetadataRoot, definedNameMap);

            foreach (TableDefinitionPart tablePart in target._worksheetPart.TableDefinitionParts) {
                if (tablePart.Table != null) {
                    RewriteDefinedNameReferences(OfficeXmlNode.FromSdk(tablePart.Table), definedNameMap);
                    tablePart.Table.Save();
                }
            }

            DrawingsPart? drawingsPart = target._worksheetPart.DrawingsPart;
            if (drawingsPart != null) {
                foreach (ChartPart chartPart in drawingsPart.ChartParts) {
                    if (chartPart.ChartSpace != null) {
                        RewriteDefinedNameReferences(OfficeXmlNode.FromSdk(chartPart.ChartSpace), definedNameMap);
                        chartPart.ChartSpace.Save();
                    }
                }
            }
        }

        private static void RewriteDefinedNameReferences(OfficeXmlNode root, IReadOnlyDictionary<string, string> definedNameMap) {
            foreach (OfficeXmlNode formula in ReadTemplateWorksheetFormulas(root)) {
                RewriteDefinedNameFormulaText(formula, definedNameMap);
            }
            foreach (OfficeXmlNode formula in root.ContentDescendants(OfficeXmlNamespaces.Chart, "f")) {
                RewriteDefinedNameFormulaText(formula, definedNameMap);
            }
            if (root.Is(WorksheetMarkup, "table")) {
                foreach (OfficeXmlNode column in root.Child(WorksheetMarkup, "tableColumns").Children(WorksheetMarkup, "tableColumn")) {
                    RewriteDefinedNameFormulaText(column.Child(WorksheetMarkup, "calculatedColumnFormula"), definedNameMap);
                    RewriteDefinedNameFormulaText(column.Child(WorksheetMarkup, "totalsRowFormula"), definedNameMap);
                }
            }
        }

        private static void RewriteDefinedNameFormulaText(OfficeXmlNode formula, IReadOnlyDictionary<string, string> definedNameMap) {
            string text = formula.InnerText;
            if (text.Length == 0) return;
            string updated = ExcelFormulaSyntaxTree.Parse(text).RewriteNames(name =>
                definedNameMap.TryGetValue(name, out string? replacement) ? replacement : name);
            if (!string.Equals(updated, text, StringComparison.Ordinal)) formula.SetInnerText(updated);
        }

        private ushort GetTemplateSheetPositionIndex(string sheetName) {
            var sheets = WorkbookRoot.Sheets?.OfType<Sheet>().ToList() ?? new List<Sheet>();
            for (ushort index = 0; index < sheets.Count; index++) {
                if (string.Equals(sheets[index].Name?.Value, sheetName, StringComparison.Ordinal)) {
                    return index;
                }
            }

            throw new ArgumentException($"Worksheet '{sheetName}' was not found.", nameof(sheetName));
        }

        private static void RemoveRelationshipBackedTemplateCopyElements(Worksheet worksheet) {
            foreach (var drawing in worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Drawing>().ToList()) {
                drawing.Remove();
            }

            foreach (var legacyDrawing in worksheet.Descendants<LegacyDrawing>().ToList()) {
                legacyDrawing.Remove();
            }

            foreach (var legacyHeaderFooterDrawing in worksheet.Descendants<LegacyDrawingHeaderFooter>().ToList()) {
                legacyHeaderFooterDrawing.Remove();
            }

            foreach (var picture in worksheet.Descendants<Picture>().ToList()) {
                picture.Remove();
            }

            foreach (var oleObjects in worksheet.Descendants<OleObjects>().ToList()) {
                oleObjects.Remove();
            }

            foreach (var controls in worksheet.Descendants<Controls>().ToList()) {
                controls.Remove();
            }

        }

        private void CopyTemplateWorksheetTableParts(ExcelSheet target) {
            TableParts? clonedTableParts = target.WorksheetRoot.GetFirstChild<TableParts>();
            if (clonedTableParts == null) {
                return;
            }

            foreach (TablePart tablePart in clonedTableParts.Elements<TablePart>().ToList()) {
                string? sourceRelationshipId = tablePart.Id?.Value;
                if (string.IsNullOrWhiteSpace(sourceRelationshipId)) {
                    tablePart.Remove();
                    continue;
                }

                if (_worksheetPart.GetPartById(sourceRelationshipId!) is not TableDefinitionPart sourceTablePart
                    || sourceTablePart.Table == null) {
                    tablePart.Remove();
                    continue;
                }

                string targetRelationshipId = GetUnusedRelationshipId(target._worksheetPart);
                TableDefinitionPart targetTablePart = target._worksheetPart.AddNewPart<TableDefinitionPart>(targetRelationshipId);
                Table clonedTable = (Table)sourceTablePart.Table.CloneNode(true);
                RewriteTemplateTableLocalReferences(OfficeXmlNode.FromSdk(clonedTable), Name, target.Name);
                clonedTable.Id = _excelDocument.AllocateTableId();

                string requestedName = clonedTable.Name?.Value ?? clonedTable.DisplayName?.Value ?? "Table";
                string tableName = EnsureValidUniqueTableName(requestedName, ExcelTableNameValidationMode.Sanitize);
                clonedTable.Name = tableName;
                clonedTable.DisplayName = tableName;
                _excelDocument.ReserveTableName(tableName);

                _excelDocument.InvalidateTableLayouts();
                targetTablePart.Table = clonedTable;
                targetTablePart.Table.Save();
                tablePart.Id = targetRelationshipId;
            }

            uint count = (uint)clonedTableParts.Elements<TablePart>().Count();
            if (count == 0) {
                clonedTableParts.Remove();
            } else {
                clonedTableParts.Count = count;
            }
        }

        private static string GetUnusedRelationshipId(OpenXmlPartContainer partContainer) {
            var existing = new HashSet<string>(StringComparer.Ordinal);
            foreach (var part in partContainer.Parts) {
                if (!string.IsNullOrWhiteSpace(part.RelationshipId)) {
                    existing.Add(part.RelationshipId);
                }
            }

            foreach (var relationship in partContainer.ExternalRelationships) {
                if (!string.IsNullOrWhiteSpace(relationship.Id)) {
                    existing.Add(relationship.Id);
                }
            }

            foreach (var relationship in partContainer.HyperlinkRelationships) {
                if (!string.IsNullOrWhiteSpace(relationship.Id)) {
                    existing.Add(relationship.Id);
                }
            }

            foreach (var relationship in partContainer.DataPartReferenceRelationships) {
                if (!string.IsNullOrWhiteSpace(relationship.Id)) {
                    existing.Add(relationship.Id);
                }
            }

            int index = 1;
            string id;
            do {
                id = "rId" + index.ToString(CultureInfo.InvariantCulture);
                index++;
            } while (existing.Contains(id));

            return id;
        }

        private void CopyTemplateWorksheetHyperlinks(ExcelSheet target) {
            Hyperlinks? hyperlinks = target.WorksheetRoot.GetFirstChild<Hyperlinks>();
            if (hyperlinks == null) {
                return;
            }

            foreach (Hyperlink hyperlink in hyperlinks.Elements<Hyperlink>().Where(hyperlink => hyperlink.Id != null).ToList()) {
                string? sourceRelationshipId = hyperlink.Id?.Value;
                HyperlinkRelationship? sourceRelationship = string.IsNullOrWhiteSpace(sourceRelationshipId)
                    ? null
                    : _worksheetPart.HyperlinkRelationships.FirstOrDefault(relationship =>
                        string.Equals(relationship.Id, sourceRelationshipId, StringComparison.OrdinalIgnoreCase));

                if (sourceRelationship == null) {
                    hyperlink.Remove();
                    continue;
                }

                string targetRelationshipId = GetUnusedRelationshipId(target._worksheetPart);
                target._worksheetPart.AddHyperlinkRelationship(sourceRelationship.Uri, sourceRelationship.IsExternal, targetRelationshipId);
                hyperlink.Id = targetRelationshipId;
            }

            if (!hyperlinks.Elements<Hyperlink>().Any()) {
                hyperlinks.Remove();
            }
        }

        private void CopyTemplateWorksheetDrawings(ExcelSheet target) {
            DocumentFormat.OpenXml.Spreadsheet.Drawing? sourceDrawing = WorksheetRoot.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>();
            if (sourceDrawing?.Id?.Value is not string sourceRelationshipId || string.IsNullOrWhiteSpace(sourceRelationshipId)) {
                return;
            }

            OpenXmlPart? sourcePart;
            try {
                sourcePart = _worksheetPart.GetPartById(sourceRelationshipId);
            } catch {
                return;
            }

            if (sourcePart is not DrawingsPart sourceDrawingsPart || sourceDrawingsPart.WorksheetDrawing == null) {
                return;
            }

            string targetRelationshipId = GetUnusedRelationshipId(target._worksheetPart);
            DrawingsPart targetDrawingsPart = target._worksheetPart.AddNewPart<DrawingsPart>(targetRelationshipId);
            CopyPartStream(sourceDrawingsPart, targetDrawingsPart);
            targetDrawingsPart.WorksheetDrawing ??= new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing();
            CopyTemplateDrawingPartRelationships(sourceDrawingsPart, targetDrawingsPart, Name, target.Name);
            targetDrawingsPart.WorksheetDrawing.Save();

            var drawing = new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = targetRelationshipId };
            LegacyDrawing? legacyDrawing = target.WorksheetRoot.GetFirstChild<LegacyDrawing>();
            LegacyDrawingHeaderFooter? legacyHeaderFooter = target.WorksheetRoot.GetFirstChild<LegacyDrawingHeaderFooter>();
            if (legacyDrawing != null) {
                target.WorksheetRoot.InsertBefore(drawing, legacyDrawing);
            } else if (legacyHeaderFooter != null) {
                target.WorksheetRoot.InsertBefore(drawing, legacyHeaderFooter);
            } else {
                target.WorksheetRoot.Append(drawing);
            }
        }

        private static void CopyTemplateDrawingPartRelationships(
            DrawingsPart sourceDrawingsPart,
            DrawingsPart targetDrawingsPart,
            string sourceSheetName,
            string targetSheetName) {
            // Relationship IDs are scoped to this fresh drawing part. Preserve them for
            // every relationship so copied XML keeps its media, chart, click and hover
            // references even when the source IDs are ordered differently.
            foreach (var relationship in sourceDrawingsPart.HyperlinkRelationships) {
                targetDrawingsPart.AddHyperlinkRelationship(relationship.Uri, relationship.IsExternal, relationship.Id);
            }

            foreach (var relationship in sourceDrawingsPart.Parts.ToList()) {
                if (relationship.OpenXmlPart is ChartPart sourceChartPart) {
                    string targetRelationshipId = relationship.RelationshipId;
                    ChartPart targetChartPart = targetDrawingsPart.AddNewPart<ChartPart>(targetRelationshipId);
                    if (sourceChartPart.ChartSpace != null) {
                        targetChartPart.ChartSpace = (DocumentFormat.OpenXml.Drawing.Charts.ChartSpace)sourceChartPart.ChartSpace.CloneNode(true);
                        RewriteChartSheetReferences(targetChartPart, sourceSheetName, targetSheetName);
                        targetChartPart.ChartSpace.Save();
                    }

                    foreach (var chartRelationship in sourceChartPart.Parts.ToList()) {
                        CopyTemplateKnownPartRelationship(chartRelationship.OpenXmlPart, targetChartPart, chartRelationship.RelationshipId);
                    }

                    continue;
                }

                if (relationship.OpenXmlPart is ImagePart sourceImagePart) {
                    string targetRelationshipId = relationship.RelationshipId;
                    CopyTemplateImagePart(sourceImagePart, targetDrawingsPart, targetRelationshipId);
                    continue;
                }

                if (IsTemplateDiagramPart(relationship.OpenXmlPart)) {
                    string targetRelationshipId = relationship.RelationshipId;
                    CopyTemplateKnownPartRelationship(relationship.OpenXmlPart, targetDrawingsPart, targetRelationshipId);
                    continue;
                }

                CopyTemplateKnownPartRelationship(relationship.OpenXmlPart, targetDrawingsPart, relationship.RelationshipId);
            }

            CopyReferencedDrawingImages(sourceDrawingsPart, targetDrawingsPart);
        }

        private static void RewriteChartSheetReferences(ChartPart chartPart, string sourceSheetName, string targetSheetName) {
            if (chartPart.ChartSpace == null || string.Equals(sourceSheetName, targetSheetName, StringComparison.Ordinal)) {
                return;
            }

            foreach (OfficeXmlNode formula in OfficeXmlNode.FromSdk(chartPart.ChartSpace).ContentDescendants(OfficeXmlNamespaces.Chart, "f")) {
                RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
            }
        }

        private static void CopyTemplateKnownPartRelationship(OpenXmlPart sourcePart, OpenXmlPartContainer targetContainer, string sourceRelationshipId) {
            if (sourcePart is ImagePart sourceImagePart) {
                ImagePart? targetImagePart = targetContainer switch {
                    ChartPart chartPart => chartPart.AddImagePart(sourceImagePart.ContentType, sourceRelationshipId),
                    ChartDrawingPart chartDrawingPart => chartDrawingPart.AddImagePart(sourceImagePart.ContentType, sourceRelationshipId),
                    DiagramDataPart diagramDataPart => diagramDataPart.AddImagePart(sourceImagePart.ContentType, sourceRelationshipId),
                    DiagramLayoutDefinitionPart diagramLayoutPart => diagramLayoutPart.AddImagePart(sourceImagePart.ContentType, sourceRelationshipId),
                    DiagramPersistLayoutPart diagramPersistLayoutPart => diagramPersistLayoutPart.AddImagePart(sourceImagePart.ContentType, sourceRelationshipId),
                    _ => null
                };
                if (targetImagePart == null) {
                    return;
                }

                CopyPartStream(sourceImagePart, targetImagePart);
                return;
            }

            if (sourcePart is ChartStylePart sourceChartStylePart && targetContainer is ChartPart targetChartPartForStyle) {
                ChartStylePart targetChartStylePart = targetChartPartForStyle.AddNewPart<ChartStylePart>(sourceRelationshipId);
                CopyPartStream(sourceChartStylePart, targetChartStylePart);
                return;
            }

            if (sourcePart is ChartColorStylePart sourceChartColorStylePart && targetContainer is ChartPart targetChartPartForColorStyle) {
                ChartColorStylePart targetChartColorStylePart = targetChartPartForColorStyle.AddNewPart<ChartColorStylePart>(sourceRelationshipId);
                CopyPartStream(sourceChartColorStylePart, targetChartColorStylePart);
                return;
            }

            if (sourcePart is ChartDrawingPart sourceChartDrawingPart && targetContainer is ChartPart targetChartPartForDrawing) {
                ChartDrawingPart targetChartDrawingPart = targetChartPartForDrawing.AddNewPart<ChartDrawingPart>(sourceRelationshipId);
                CopyPartStream(sourceChartDrawingPart, targetChartDrawingPart);
                CopyTemplateChildPartRelationships(sourceChartDrawingPart, targetChartDrawingPart);

                return;
            }

            if (sourcePart is DiagramColorsPart sourceDiagramColorsPart && targetContainer is DrawingsPart targetDrawingsPartForColors) {
                DiagramColorsPart targetDiagramColorsPart = targetDrawingsPartForColors.AddNewPart<DiagramColorsPart>(sourceRelationshipId);
                CopyPartStream(sourceDiagramColorsPart, targetDiagramColorsPart);
                CopyTemplateChildPartRelationships(sourceDiagramColorsPart, targetDiagramColorsPart);
                return;
            }

            if (sourcePart is DiagramDataPart sourceDiagramDataPart && targetContainer is DrawingsPart targetDrawingsPartForData) {
                DiagramDataPart targetDiagramDataPart = targetDrawingsPartForData.AddNewPart<DiagramDataPart>(sourceRelationshipId);
                CopyPartStream(sourceDiagramDataPart, targetDiagramDataPart);
                CopyTemplateChildPartRelationships(sourceDiagramDataPart, targetDiagramDataPart);
                return;
            }

            if (sourcePart is DiagramLayoutDefinitionPart sourceDiagramLayoutPart && targetContainer is DrawingsPart targetDrawingsPartForLayout) {
                DiagramLayoutDefinitionPart targetDiagramLayoutPart = targetDrawingsPartForLayout.AddNewPart<DiagramLayoutDefinitionPart>(sourceRelationshipId);
                CopyPartStream(sourceDiagramLayoutPart, targetDiagramLayoutPart);
                CopyTemplateChildPartRelationships(sourceDiagramLayoutPart, targetDiagramLayoutPart);
                return;
            }

            if (sourcePart is DiagramPersistLayoutPart sourceDiagramPersistLayoutPart && targetContainer is DrawingsPart targetDrawingsPartForPersistLayout) {
                DiagramPersistLayoutPart targetDiagramPersistLayoutPart = targetDrawingsPartForPersistLayout.AddNewPart<DiagramPersistLayoutPart>(sourceRelationshipId);
                CopyPartStream(sourceDiagramPersistLayoutPart, targetDiagramPersistLayoutPart);
                CopyTemplateChildPartRelationships(sourceDiagramPersistLayoutPart, targetDiagramPersistLayoutPart);
                return;
            }

            if (sourcePart is DiagramStylePart sourceDiagramStylePart && targetContainer is DrawingsPart targetDrawingsPartForStyle) {
                DiagramStylePart targetDiagramStylePart = targetDrawingsPartForStyle.AddNewPart<DiagramStylePart>(sourceRelationshipId);
                CopyPartStream(sourceDiagramStylePart, targetDiagramStylePart);
                CopyTemplateChildPartRelationships(sourceDiagramStylePart, targetDiagramStylePart);
                return;
            }

            if (sourcePart is EmbeddedPackagePart sourceEmbeddedPackagePart && targetContainer is ChartPart targetChartPartForEmbeddedPackage) {
                EmbeddedPackagePart targetEmbeddedPackagePart = targetChartPartForEmbeddedPackage.AddEmbeddedPackagePart(sourceEmbeddedPackagePart.ContentType, sourceRelationshipId);
                CopyPartStream(sourceEmbeddedPackagePart, targetEmbeddedPackagePart);
            }
        }

        private static bool IsTemplateDiagramPart(OpenXmlPart sourcePart) {
            return sourcePart is DiagramColorsPart
                || sourcePart is DiagramDataPart
                || sourcePart is DiagramLayoutDefinitionPart
                || sourcePart is DiagramPersistLayoutPart
                || sourcePart is DiagramStylePart;
        }

        private static void CopyTemplateChildPartRelationships(OpenXmlPart sourcePart, OpenXmlPart targetPart) {
            foreach (var relationship in sourcePart.Parts.ToList()) {
                CopyTemplateKnownPartRelationship(relationship.OpenXmlPart, targetPart, relationship.RelationshipId);
            }
        }

        private static void CopyTemplateImagePart(ImagePart sourceImagePart, DrawingsPart targetDrawingsPart, string targetRelationshipId) {
            ImagePart targetImagePart = targetDrawingsPart.AddImagePart(sourceImagePart.ContentType, targetRelationshipId);
            CopyPartStream(sourceImagePart, targetImagePart);
        }

        private static void CopyReferencedDrawingImages(DrawingsPart sourceDrawingsPart, DrawingsPart targetDrawingsPart) {
            if (targetDrawingsPart.WorksheetDrawing == null) {
                return;
            }

            foreach (var blip in targetDrawingsPart.WorksheetDrawing.Descendants<DocumentFormat.OpenXml.Drawing.Blip>()) {
                string? sourceRelationshipId = blip.Embed?.Value;
                if (string.IsNullOrWhiteSpace(sourceRelationshipId)) {
                    continue;
                }

                if (TryGetPartById(targetDrawingsPart, sourceRelationshipId!) != null) {
                    continue;
                }

                if (TryGetPartById(sourceDrawingsPart, sourceRelationshipId!) is not ImagePart sourceImagePart) {
                    continue;
                }

                string targetRelationshipId = GetUnusedRelationshipId(targetDrawingsPart);
                CopyTemplateImagePart(sourceImagePart, targetDrawingsPart, targetRelationshipId);
                blip.Embed = targetRelationshipId;
            }
        }

        private static OpenXmlPart? TryGetPartById(OpenXmlPartContainer container, string relationshipId) {
            try {
                return container.GetPartById(relationshipId);
            } catch {
                return null;
            }
        }

        private static void CopyPartStream(OpenXmlPart sourcePart, OpenXmlPart targetPart) {
            using (Stream sourceStream = sourcePart.GetStream(FileMode.Open, FileAccess.Read))
            using (Stream targetStream = targetPart.GetStream(FileMode.Create, FileAccess.Write)) {
                sourceStream.CopyTo(targetStream);
            }
        }

        private void CopyTemplateWorksheetComments(ExcelSheet target) {
            WorksheetCommentsPart? sourceCommentsPart = _worksheetPart.WorksheetCommentsPart;
            if (sourceCommentsPart?.Comments?.CommentList?.Elements<Comment>().Any() != true) {
                return;
            }

            string commentsRelationshipId = GetUnusedRelationshipId(target._worksheetPart);
            WorksheetCommentsPart targetCommentsPart = target._worksheetPart.AddNewPart<WorksheetCommentsPart>(commentsRelationshipId);
            targetCommentsPart.Comments = (Comments)sourceCommentsPart.Comments.CloneNode(true);
            targetCommentsPart.Comments.Save();

            LegacyDrawing? sourceLegacyDrawing = WorksheetRoot.GetFirstChild<LegacyDrawing>();
            if (sourceLegacyDrawing?.Id?.Value is not string sourceLegacyRelationshipId
                || string.IsNullOrWhiteSpace(sourceLegacyRelationshipId)) {
                return;
            }

            OpenXmlPart? sourceLegacyPart;
            try {
                sourceLegacyPart = _worksheetPart.GetPartById(sourceLegacyRelationshipId);
            } catch {
                return;
            }

            if (sourceLegacyPart is not VmlDrawingPart sourceVmlPart) {
                return;
            }

            string vmlRelationshipId = GetUnusedRelationshipId(target._worksheetPart);
            CommitCommentVmlChanges();
            VmlDrawingPart targetVmlPart = target._worksheetPart.AddNewPart<VmlDrawingPart>(vmlRelationshipId);
            using (Stream sourceStream = sourceVmlPart.GetStream(FileMode.Open, FileAccess.Read))
            using (Stream targetStream = targetVmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                sourceStream.CopyTo(targetStream);
            }

            var legacyDrawing = new LegacyDrawing { Id = vmlRelationshipId };
            LegacyDrawingHeaderFooter? legacyHeaderFooter = target.WorksheetRoot.GetFirstChild<LegacyDrawingHeaderFooter>();
            if (legacyHeaderFooter != null) {
                target.WorksheetRoot.InsertBefore(legacyDrawing, legacyHeaderFooter);
            } else {
                target.WorksheetRoot.Append(legacyDrawing);
            }
        }
    }
}
