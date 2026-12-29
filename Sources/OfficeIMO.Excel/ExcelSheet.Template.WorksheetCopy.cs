using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal ExcelSheet CopyTemplateWorksheet(string sheetName) {
            ExcelSheet target = _excelDocument.AddSheet(sheetName, ExcelSheetNameValidationMode.Sanitize);
            OfficeXmlNode source = WorksheetMetadataRoot;
            OfficeXmlNode worksheet = source.Clone(preserveMarkup: true);
            RemoveRelationshipBackedTemplateCopyElements(worksheet);
            using var markup = new MemoryStream();
            ExcelXmlPartWriter.WritePreservingLineEndings(markup, writer => ExcelPartRef.WriteMarkup(worksheet, writer));
            OfficeXmlNode attached = ExcelPartRef.WorksheetForMetadata(target).SetRootMarkup(markup.ToArray());
            _excelDocument.CarryDefaultWidthColumns(_excelDocument, source, attached);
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

        internal static IEnumerable<OfficeXmlNode> ReadWorksheetExtensionFormulas(OfficeXmlNode worksheet, bool includeSparklines = true) {
            foreach (OfficeXmlNode group in includeSparklines ? FindSparklineGroups(worksheet) : Enumerable.Empty<OfficeXmlNode>()) {
                OfficeXmlNode dateRange = group.Child(ExcelFormulaNamespace, "f");
                if (dateRange.Exists) yield return dateRange;
                foreach (OfficeXmlNode sparkline in FindSparklines(group)) {
                    OfficeXmlNode formula = sparkline.Child(ExcelFormulaNamespace, "f");
                    if (formula.Exists) yield return formula;
                }
            }

            foreach (OfficeXmlNode extension in worksheet.Child(WorksheetMarkup, "extLst").Children(WorksheetMarkup, "ext")) {
                string? uri = extension.Attribute("uri");
                if (string.Equals(uri, ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)) {
                    foreach (OfficeXmlNode validation in extension.Child(Spreadsheet2010Namespace, "dataValidations").Children()) {
                        if (!validation.Is(Spreadsheet2010Namespace, "dataValidation")) continue;
                        OfficeXmlNode first = validation.Child(Spreadsheet2010Namespace, "formula1").Child(ExcelFormulaNamespace, "f");
                        OfficeXmlNode second = validation.Child(Spreadsheet2010Namespace, "formula2").Child(ExcelFormulaNamespace, "f");
                        if (first.Exists) yield return first;
                        if (second.Exists) yield return second;
                    }
                } else if (string.Equals(uri, ExcelExtensionUris.ConditionalFormatting, StringComparison.OrdinalIgnoreCase)) {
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
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode definedNames = workbook.Root.Child(WorksheetMarkup, "definedNames");
            if (definedNames.IsNone) {
                return;
            }

            ushort sourceSheetPosition = GetTemplateSheetPositionIndex(Name);
            ushort targetSheetPosition = GetTemplateSheetPositionIndex(target.Name);
            var sourceNames = definedNames.Children(WorksheetMarkup, "definedName").ToList()
                .Where(name => name.UInt32Attribute("localSheetId") == sourceSheetPosition)
                .ToList();
            if (sourceNames.Count == 0) {
                return;
            }

            foreach (OfficeXmlNode sourceName in sourceNames) {
                string? definedName = sourceName.Attribute("name");
                if (string.IsNullOrWhiteSpace(definedName)) {
                    continue;
                }

                foreach (OfficeXmlNode existing in definedNames.Children(WorksheetMarkup, "definedName").ToList()
                    .Where(name => name.UInt32Attribute("localSheetId") == targetSheetPosition
                        && string.Equals(name.Attribute("name"), definedName, StringComparison.OrdinalIgnoreCase))
                    .ToList()) {
                    existing.Remove();
                }

                var clone = sourceName.Clone(preserveMarkup: true);
                clone.SetUInt32Attribute("localSheetId", targetSheetPosition);
                RewriteTemplateFormulaText(clone, Name, target.Name);

                definedNames.Append(clone);
            }

            workbook.SaveRoot();
        }

        private Dictionary<string, string> CopyTemplateWorksheetWorkbookScopedDefinedNames(ExcelSheet target) {
            var copiedNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode definedNames = workbook.Root.Child(WorksheetMarkup, "definedNames");
            if (definedNames.IsNone) {
                return copiedNames;
            }

            var existingNames = new HashSet<string>(definedNames.Children(WorksheetMarkup, "definedName").ToList()
                .Where(name => name.Attribute("localSheetId") == null && !string.IsNullOrWhiteSpace(name.Attribute("name")))
                .Select(name => name.Attribute("name")!), StringComparer.OrdinalIgnoreCase);
            var sourceNames = definedNames.Children(WorksheetMarkup, "definedName").ToList()
                .Where(name => name.Attribute("localSheetId") == null
                    && !IsTemplateBuiltInDefinedName(name.Attribute("name"))
                    && !string.IsNullOrWhiteSpace(name.Attribute("name"))
                    && DefinedNameReferencesTemplateSheet(name.InnerText, Name, target.Name))
                .ToList();
            if (sourceNames.Count == 0) {
                return copiedNames;
            }

            foreach (OfficeXmlNode sourceName in sourceNames) {
                string sourceDefinedName = sourceName.Attribute("name")!;
                string targetDefinedName = CreateTemplateWorkbookDefinedName(sourceDefinedName, target.Name, existingNames);
                existingNames.Add(targetDefinedName);

                var clone = sourceName.Clone(preserveMarkup: true);
                clone.SetAttribute("name", targetDefinedName);
                clone.SetAttribute("localSheetId", null);
                RewriteTemplateFormulaText(clone, Name, target.Name);

                definedNames.Append(clone);
                copiedNames[sourceDefinedName] = targetDefinedName;
            }

            workbook.SaveRoot();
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

            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(target);
            foreach (ExcelPartRef tablePart in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                if (tablePart.Root.IsNone) continue;
                RewriteDefinedNameReferences(tablePart.Root, definedNameMap);
                tablePart.SaveRoot();
            }

            foreach (ExcelPartRef chartPart in worksheet.Drawings.PartsOfKind(ExcelPartKind.Chart)
                .Concat(worksheet.Drawings.PartsOfKind(ExcelPartKind.ExtendedChart))) {
                if (chartPart.Root.IsNone) continue;
                RewriteDefinedNameReferences(chartPart.Root, definedNameMap);
                chartPart.SaveRoot();
            }
        }

        private static void RewriteDefinedNameReferences(OfficeXmlNode root, IReadOnlyDictionary<string, string> definedNameMap) {
            foreach (OfficeXmlNode formula in ReadTemplateWorksheetFormulas(root)) {
                RewriteDefinedNameFormulaText(formula, definedNameMap);
            }
            foreach (OfficeXmlNode formula in root.ContentDescendants(OfficeXmlNamespaces.Chart, "f")) {
                RewriteDefinedNameFormulaText(formula, definedNameMap);
            }
            if (root.LocalName == "chartSpace" && !root.Is(OfficeXmlNamespaces.Chart, "chartSpace")) {
                foreach (OfficeXmlNode formula in ExcelDrawingXml.DescendantsNamed(root, "f")) RewriteDefinedNameFormulaText(formula, definedNameMap);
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
            var sheets = ExcelPartRef.Workbook(_excelDocument).Root.Child(WorksheetMarkup, "sheets")
                .Children(WorksheetMarkup, "sheet").ToList();
            for (ushort index = 0; index < sheets.Count; index++) {
                if (string.Equals(sheets[index].Attribute("name"), sheetName, StringComparison.Ordinal)) {
                    return index;
                }
            }

            throw new ArgumentException($"Worksheet '{sheetName}' was not found.", nameof(sheetName));
        }

        private static void RemoveRelationshipBackedTemplateCopyElements(OfficeXmlNode worksheet) {
            foreach (string name in new[] { "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls" }) {
                foreach (OfficeXmlNode node in SelectedWorksheetMetadataChildren(worksheet, name).ToList()) {
                    node.RemoveKeepingLeadingMarkup();
                }
            }
        }

        private void CopyTemplateWorksheetTableParts(ExcelSheet target) {
            OfficeXmlNode clonedTableParts = SelectedWorksheetMetadataChildren(target.WorksheetMetadataRoot, "tableParts").FirstOrDefault();
            if (clonedTableParts.IsNone) return;
            ExcelPartRef source = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef destination = ExcelPartRef.WorksheetForMetadata(target);
            foreach (OfficeXmlNode tablePart in SelectedWorksheetMetadataChildren(clonedTableParts, "tablePart").ToList()) {
                ExcelPartRef original = source.GetPartById(tablePart.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (original.Kind != ExcelPartKind.Table || original.Root.IsNone) {
                    tablePart.RemoveKeepingLeadingMarkup();
                    continue;
                }

                string targetRelationshipId = GetUnusedRelationshipId(destination);
                ExcelPartRef targetTablePart = destination.AddNewPart(ExcelPartKind.Table, targetRelationshipId);
                OfficeXmlNode clonedTable = original.Root.Clone(preserveMarkup: true);
                RewriteTemplateTableLocalReferences(clonedTable, Name, target.Name);
                clonedTable.SetUInt32Attribute("id", _excelDocument.AllocateTableId());
                string requestedName = clonedTable.Attribute("name") ?? clonedTable.Attribute("displayName") ?? "Table";
                string tableName = EnsureValidUniqueTableName(requestedName, ExcelTableNameValidationMode.Sanitize);
                clonedTable.SetAttribute("name", tableName);
                clonedTable.SetAttribute("displayName", tableName);
                _excelDocument.ReserveTableName(tableName);
                _excelDocument.InvalidateTableLayouts();
                targetTablePart.SetRootMarkup(clonedTable.OuterXmlPreservingMarkup());
                targetTablePart.SaveRoot();
                tablePart.SetAttribute(OfficeXmlNamespaces.Relationships, "id", targetRelationshipId);
            }

            uint count = (uint)SelectedWorksheetMetadataChildren(clonedTableParts, "tablePart").Count();
            if (count == 0 && clonedTableParts.FirstChild.IsNone)
                clonedTableParts.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            else
                clonedTableParts.SetUInt32Attribute("count", count);
        }

        private static string GetUnusedRelationshipId(ExcelPartRef part) {
            var existing = new HashSet<string>(part.RelationshipIds(), StringComparer.OrdinalIgnoreCase);
            int index = 1;
            string id;
            do {
                id = "rId" + index.ToString(CultureInfo.InvariantCulture);
                index++;
            } while (existing.Contains(id));

            return id;
        }

        private void CopyTemplateWorksheetHyperlinks(ExcelSheet target) {
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(target.WorksheetMetadataRoot, "hyperlinks").FirstOrDefault();
            if (hyperlinks.IsNone) return;
            ExcelPartRef source = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef destination = ExcelPartRef.WorksheetForMetadata(target);
            foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink").ToList()) {
                string? sourceId = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (sourceId == null) continue;
                var relationship = source.Hyperlinks().FirstOrDefault(candidate => string.Equals(candidate.Id, sourceId, StringComparison.OrdinalIgnoreCase));
                if (relationship.Target == null) {
                    hyperlink.RemoveKeepingLeadingMarkup();
                    continue;
                }

                string targetId = GetUnusedRelationshipId(destination);
                destination.AddHyperlink(relationship.Target, relationship.IsExternal, targetId);
                hyperlink.SetAttribute(OfficeXmlNamespaces.Relationships, "id", targetId);
            }

            if (hyperlinks.FirstChild.IsNone) hyperlinks.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        }

        private void CopyTemplateWorksheetDrawings(ExcelSheet target) {
            OfficeXmlNode sourceDrawing = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "drawing").FirstOrDefault();
            ExcelPartRef source = ExcelPartRef.WorksheetForMetadata(this)
                .GetPartById(sourceDrawing.Attribute(OfficeXmlNamespaces.Relationships, "id"));
            if (source.Kind != ExcelPartKind.Drawings || source.Root.IsNone) return;

            ExcelPartRef destination = ExcelPartRef.WorksheetForMetadata(target);
            string id = GetUnusedRelationshipId(destination);
            ExcelPartRef drawings = destination.AddNewPart(ExcelPartKind.Drawings, id);
            drawings.SetRootMarkup(source.Root.OuterXmlPreservingMarkup());
            CopyTemplateDrawingPartRelationships(source, drawings, Name, target.Name);
            drawings.SaveRoot();

            OfficeXmlNode worksheet = target.WorksheetMetadataRoot;
            OfficeXmlNode before = SelectedWorksheetMetadataChildren(worksheet, "legacyDrawing").FirstOrDefault();
            if (before.IsNone) before = SelectedWorksheetMetadataChildren(worksheet, "legacyDrawingHF").FirstOrDefault();
            AddTemplateDrawingReference(worksheet, "drawing", id, before);
        }

        private static void AddTemplateDrawingReference(OfficeXmlNode worksheet, string name, string relationshipId, OfficeXmlNode before) {
            OfficeXmlNode element = worksheet.CreateElement(WorksheetMarkup, name);
            element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
            if (before.Exists) before.Parent.InsertBefore(element, before);
            else worksheet.Append(element);
        }

        private static void CopyTemplateDrawingPartRelationships(
            ExcelPartRef source, ExcelPartRef destination, string sourceSheetName, string targetSheetName) {
            // Preserve IDs in the fresh drawing so media, chart, click and hover references still resolve.
            foreach (var relationship in source.Hyperlinks()) {
                destination.AddHyperlink(relationship.Target, relationship.IsExternal, relationship.Id);
            }

            foreach ((string id, ExcelPartRef part) in source.Parts) {
                if (part.Kind == ExcelPartKind.Chart) {
                    ExcelPartRef chart = destination.AddNewPart(ExcelPartKind.Chart, id);
                    if (part.Root.Exists) {
                        OfficeXmlNode root = chart.SetRootMarkup(part.Root.OuterXmlPreservingMarkup());
                        foreach (OfficeXmlNode formula in root.ContentDescendants(OfficeXmlNamespaces.Chart, "f")) {
                            RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
                        }
                        chart.SaveRoot();
                    }
                    CopyTemplateChildPartRelationships(part, chart);
                } else if (part.Kind == ExcelPartKind.ExtendedChart) {
                    // An Excel 2016 chart keeps its own style, colours and embedded data as child parts.
                    ExcelPartRef chart = destination.AddNewPart(ExcelPartKind.ExtendedChart, id);
                    if (part.Root.Exists) {
                        OfficeXmlNode root = chart.SetRootMarkup(part.Root.OuterXmlPreservingMarkup());
                        foreach (OfficeXmlNode formula in ExcelDrawingXml.DescendantsNamed(root, "f")) {
                            RewriteTemplateFormulaText(formula, sourceSheetName, targetSheetName);
                        }
                        chart.SaveRoot();
                    }
                    CopyTemplateChildPartRelationships(part, chart);
                } else {
                    CopyTemplateKnownPartRelationship(part, destination, id);
                }
            }

            foreach (OfficeXmlNode blip in destination.Root.ContentDescendants(OfficeXmlNamespaces.DrawingML, "blip")) {
                string? sourceId = blip.Attribute(OfficeXmlNamespaces.Relationships, "embed");
                if (sourceId == null || destination.GetPartById(sourceId).Exists) continue;
                ExcelPartRef image = source.GetPartById(sourceId);
                if (image.Kind != ExcelPartKind.Image) continue;
                string targetId = GetUnusedRelationshipId(destination);
                CopyTemplateKnownPartRelationship(image, destination, targetId);
                blip.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", targetId);
            }
        }

        private static void CopyTemplateKnownPartRelationship(ExcelPartRef source, ExcelPartRef destination, string id) {
            ExcelPartKind kind = source.Kind;
            ExcelPartKind parent = destination.Kind;
            if (kind == ExcelPartKind.Image && parent is ExcelPartKind.Drawings or ExcelPartKind.Chart or ExcelPartKind.ExtendedChart or ExcelPartKind.ChartDrawing
                or ExcelPartKind.DiagramData or ExcelPartKind.DiagramLayout or ExcelPartKind.DiagramPersistLayout
                || kind == ExcelPartKind.EmbeddedPackage && parent is ExcelPartKind.Chart or ExcelPartKind.ExtendedChart) {
                CopyPartStream(source, destination.AddBinaryPart(kind, source.ContentType, id));
                return;
            }
            if (parent is ExcelPartKind.Chart or ExcelPartKind.ExtendedChart && kind is ExcelPartKind.ChartStyle or ExcelPartKind.ChartColorStyle or ExcelPartKind.ChartDrawing
                || parent == ExcelPartKind.Drawings && kind is ExcelPartKind.DiagramColors or ExcelPartKind.DiagramData
                    or ExcelPartKind.DiagramLayout or ExcelPartKind.DiagramPersistLayout or ExcelPartKind.DiagramStyle) {
                ExcelPartRef copied = destination.AddNewPart(kind, id);
                CopyPartStream(source, copied);
                if (kind is not (ExcelPartKind.ChartStyle or ExcelPartKind.ChartColorStyle))
                    CopyTemplateChildPartRelationships(source, copied);
            }
        }

        private static void CopyTemplateChildPartRelationships(ExcelPartRef source, ExcelPartRef destination) {
            // Chart text and shapes can link out; their r:id values stay, so the links keep their IDs.
            foreach (var relationship in source.Hyperlinks()) {
                destination.AddHyperlink(relationship.Target, relationship.IsExternal, relationship.Id);
            }
            foreach ((string id, ExcelPartRef part) in source.Parts) CopyTemplateKnownPartRelationship(part, destination, id);
        }

        private static void CopyPartStream(ExcelPartRef source, ExcelPartRef target) {
            using Stream stream = source.OpenRead();
            target.Feed(stream);
        }

        private void CopyTemplateWorksheetComments(ExcelSheet target) {
            ExcelPartRef source = ExcelPartRef.WorksheetForMetadata(this);
            OfficeXmlNode comments = source.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root;
            if (comments.Child(WorksheetMarkup, "commentList").Child(WorksheetMarkup, "comment").IsNone) return;

            ExcelPartRef destination = ExcelPartRef.WorksheetForMetadata(target);
            string commentsId = GetUnusedRelationshipId(destination);
            ExcelPartRef copiedComments = destination.AddNewPart(ExcelPartKind.WorksheetComments, commentsId);
            copiedComments.SetRootMarkup(comments.OuterXmlPreservingMarkup());
            copiedComments.SaveRoot();

            OfficeXmlNode drawing = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "legacyDrawing").FirstOrDefault();
            ExcelPartRef vml = source.GetPartById(drawing.Attribute(OfficeXmlNamespaces.Relationships, "id"));
            if (vml.Kind != ExcelPartKind.VmlDrawing) return;

            string vmlId = GetUnusedRelationshipId(destination);
            CommitCommentVmlChanges();
            CopyPartStream(vml, destination.AddNewPart(ExcelPartKind.VmlDrawing, vmlId));
            OfficeXmlNode worksheet = target.WorksheetMetadataRoot;
            OfficeXmlNode before = SelectedWorksheetMetadataChildren(worksheet, "legacyDrawingHF").FirstOrDefault();
            AddTemplateDrawingReference(worksheet, "legacyDrawing", vmlId, before);
        }
    }
}
