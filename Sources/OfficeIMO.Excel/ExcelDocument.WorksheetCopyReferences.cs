using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // The namespace of the xm:f formulas in worksheet extensions, and of the formulas in extended (chartex) charts.
        private const string OfficeExcelFormulaNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
        private const string ExtendedChartNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";

        private void RewriteCopiedWorksheetReferences(
            ExcelPartRef worksheetPart,
            IReadOnlyDictionary<string, string> sheetNameMap,
            IReadOnlyDictionary<string, string>? tableNameMap = null,
            string? targetSheetName = null) {
            ExcelSheet sheet = GetWorksheetForPart(worksheetPart);
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            bool worksheetChanged = RewriteWorksheetSheetReferences(worksheet, grid, sheetNameMap);
            if (tableNameMap?.Count > 0) {
                worksheetChanged |= RewriteStructuredTableReferences(worksheet, grid, tableNameMap);
            }

            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                if (table.IsNone) {
                    continue;
                }

                bool tableChanged = false;
                foreach (OfficeXmlNode formula in TableFormulaElements(table)) {
                    tableChanged |= RewriteFormulaSheetReference(formula, sheetNameMap);
                }

                if (tableNameMap?.Count > 0) {
                    tableChanged |= RewriteStructuredTableReferences(table, tableNameMap);
                }

                if (tableChanged) {
                    tablePart.SaveRoot();
                }
            }

            if (worksheetChanged) {
                sheet.SaveWorksheetMetadata();
            }

            RewriteCopiedChartReferences(worksheetPart, sheetNameMap, tableNameMap, targetSheetName: targetSheetName);
        }

        /// <summary>Rewrites references in both standard and extended chart series.</summary>
        private static void RewriteCopiedChartReferences(ExcelPartRef worksheetPart,
            IReadOnlyDictionary<string, string>? sheetNameMap = null,
            IReadOnlyDictionary<string, string>? tableNameMap = null,
            IReadOnlyDictionary<int, int>? externalReferenceMap = null,
            string? targetSheetName = null) {
            ExcelPartRef drawingsPart = worksheetPart.Drawings;
            if (drawingsPart.IsNone) return;
            foreach (ExcelPartRef part in ChartParts(drawingsPart)) {
                OfficeXmlNode root = part.Root;
                if (root.IsNone) continue;
                bool changed = false;
                foreach (OfficeXmlNode formula in ChartFormulaElements(root)) {
                    if (sheetNameMap != null) changed |= RewriteFormulaSheetReference(formula, sheetNameMap);
                    // Excel stores a current-workbook chart name as [0]!Name. Copied names are
                    // sheet-scoped, so bind this formula to the copied sheet's name.
                    string text = formula.InnerText;
                    if (targetSheetName != null && text.StartsWith("[0]!", StringComparison.Ordinal)) {
                        formula.SetInnerText("'" + targetSheetName.Replace("'", "''") + "'!" + text.Substring(4));
                        changed = true;
                    }
                    if (tableNameMap != null) changed |= RewriteStructuredTableFormula(formula, tableNameMap);
                    if (externalReferenceMap != null) changed |= RewriteExternalWorkbookReferenceIndexFormula(formula, externalReferenceMap);
                }
                if (changed) part.SaveRoot();
            }
        }

        /// <summary>The chart parts of a drawing, then its extended chart parts.</summary>
        private static IEnumerable<ExcelPartRef> ChartParts(ExcelPartRef drawingsPart) =>
            drawingsPart.PartsOfKind(ExcelPartKind.Chart).Concat(drawingsPart.PartsOfKind(ExcelPartKind.ExtendedChart));

        private static IEnumerable<OfficeXmlNode> ChartFormulaElements(OfficeXmlNode root) {
            return root.Descendants(OfficeXmlNamespaces.Chart, "f")
                .Concat(DescendantsNamed(root, ExtendedChartNamespace, "f"));
        }

        /// <summary>The <c>formula</c>, then <c>formula1</c>, then <c>formula2</c> elements below a worksheet element.</summary>
        private static IEnumerable<OfficeXmlNode> WorksheetFormulaElements(OfficeXmlNode root) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            return root.Descendants(ns, "formula")
                .Concat(root.Descendants(ns, "formula1"))
                .Concat(root.Descendants(ns, "formula2"));
        }

        /// <summary>The <c>xm:f</c> formulas below a worksheet element, which extensions use.</summary>
        private static IEnumerable<OfficeXmlNode> OfficeFormulaElements(OfficeXmlNode root) =>
            DescendantsNamed(root, OfficeExcelFormulaNamespace, "f");

        /// <summary>The calculated-column formulas of a table, then its totals-row formulas.</summary>
        private static IEnumerable<OfficeXmlNode> TableFormulaElements(OfficeXmlNode table) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            return table.Descendants(ns, "calculatedColumnFormula").Concat(table.Descendants(ns, "totalsRowFormula"));
        }

        /// <summary>The elements below <paramref name="root"/> in a namespace outside the fixed ones, in document order.</summary>
        private static IEnumerable<OfficeXmlNode> DescendantsNamed(OfficeXmlNode root, string namespaceUri, string localName) =>
            ExcelWorksheetMarkupScan.SelfAndDescendants(root).Skip(1).Where(element => element.Is(namespaceUri, localName)).ToList();

        private static bool RewriteStructuredTableReferences(OfficeXmlNode worksheet, ExcelWorksheetGrid grid, IReadOnlyDictionary<string, string> tableNameMap) {
            if (!HasRenamedTables(tableNameMap)) return false;
            bool changed = false;
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(grid)) {
                string text = formula.Text;
                string rewritten = RewriteStructuredTableReferences(text, tableNameMap);
                if (!string.Equals(text, rewritten, StringComparison.Ordinal)) {
                    formula.Text = rewritten;
                    changed = true;
                }
            }
            foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet))
                changed |= RewriteStructuredTableFormula(formula, tableNameMap);
            foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) {
                string value = threshold.Attribute("val")!;
                string rewritten = RewriteStructuredTableReferences(value, tableNameMap);
                if (!string.Equals(rewritten, value, StringComparison.Ordinal)) {
                    threshold.SetAttribute("val", rewritten);
                    changed = true;
                }
            }
            foreach (OfficeXmlNode formula in OfficeFormulaElements(worksheet))
                changed |= RewriteStructuredTableFormula(formula, tableNameMap);
            return changed;
        }

        private static bool RewriteStructuredTableReferences(OfficeXmlNode table, IReadOnlyDictionary<string, string> tableNameMap) {
            if (!HasRenamedTables(tableNameMap)) return false;
            bool changed = false;
            foreach (OfficeXmlNode formula in TableFormulaElements(table))
                changed |= RewriteStructuredTableFormula(formula, tableNameMap);
            return changed;
        }

        private static bool HasRenamedTables(IReadOnlyDictionary<string, string> tableNameMap) {
            foreach (var pair in tableNameMap) {
                if (!string.Equals(pair.Key, pair.Value, StringComparison.Ordinal)) return true;
            }
            return false;
        }

        private static bool RewriteStructuredTableFormula(OfficeXmlNode formula, IReadOnlyDictionary<string, string> tableNameMap) {
            string text = formula.InnerText;
            string rewritten = RewriteStructuredTableReferences(text, tableNameMap);
            if (string.Equals(text, rewritten, StringComparison.Ordinal)) return false;
            formula.SetInnerText(rewritten);
            return true;
        }

        private void CopyReferencedDefinedNamesFromSource(
            ExcelDocument sourceDocument,
            ExcelSheet targetSheet,
            IReadOnlyDictionary<string, string> sheetNameMap,
            IReadOnlyDictionary<string, string>? tableNameMap = null,
            IReadOnlyDictionary<int, int>? externalReferenceMap = null,
            bool layoutFormulasOnly = false) {
            ushort targetSheetPosition = GetSheetPositionIndex(targetSheet);
            var sourceSheetNamesByPosition = sourceDocument.GetSheetNamesByPosition();
            string? currentSourceSheetName = sheetNameMap
                .FirstOrDefault(mapping => string.Equals(mapping.Value, targetSheet.Name, StringComparison.OrdinalIgnoreCase))
                .Key;
            if (string.IsNullOrEmpty(currentSourceSheetName)) {
                return;
            }

            ExcelSheet sourceSheet = sourceDocument.GetSheet(currentSourceSheetName!);
            var copiedSourceSheetNames = new HashSet<string>(sheetNameMap.Keys, StringComparer.OrdinalIgnoreCase);
            IReadOnlyList<OfficeXmlNode> referencedSourceNames = ResolveReferencedDefinedNamesFromSource(
                sourceDocument,
                sourceSheet,
                copiedSourceSheetNames,
                layoutFormulasOnly);
            var plannedCopies = new List<(OfficeXmlNode Clone, ushort DestinationSheetPosition, string Name)>();
            foreach (OfficeXmlNode sourceName in referencedSourceNames) {
                string name = sourceName.Attribute("name")!;
                ushort destinationSheetPosition = targetSheetPosition;
                if (sourceName.UInt32Attribute("localSheetId") is uint localSheetId) {
                    if (!sourceSheetNamesByPosition.TryGetValue((ushort)localSheetId, out string? sourceNameOwner)
                        || !sheetNameMap.TryGetValue(sourceNameOwner, out string? targetNameOwner)
                        || !TryGetSheetPositionIndexByName(targetNameOwner, out destinationSheetPosition)) {
                        continue;
                    }
                }

                OfficeXmlNode clone = sourceName.Clone();
                clone.SetUInt32Attribute("localSheetId", destinationSheetPosition);
                clone.SetAttribute("name", name);
                string text = clone.InnerText;
                if (!string.IsNullOrEmpty(text)) {
                    clone.SetInnerText(RewriteCopiedFormula(text, sheetNameMap, tableNameMap, externalReferenceMap));
                }

                plannedCopies.Add((clone, destinationSheetPosition, name));
            }

            if (plannedCopies.Count == 0) {
                return;
            }

            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            OfficeXmlNode targetDefinedNames = GetOrCreateWorkbookDefinedNames(workbookPart);
            foreach (var plannedCopy in plannedCopies) {
                foreach (OfficeXmlNode existing in targetDefinedNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                    .Where(item => item.UInt32Attribute("localSheetId") is uint scope
                        && scope == plannedCopy.DestinationSheetPosition
                        && string.Equals(item.Attribute("name"), plannedCopy.Name, StringComparison.OrdinalIgnoreCase))
                    .ToList()) {
                    existing.Remove();
                }

                targetDefinedNames.Append(plannedCopy.Clone);
            }

            workbookPart.SaveRoot();
        }

        /// <summary>The workbook's <c>definedNames</c> element, added in schema order when it is missing.</summary>
        private static OfficeXmlNode GetOrCreateWorkbookDefinedNames(ExcelPartRef workbookPart) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode workbook = workbookPart.Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode definedNames = workbook.Child(ns, "definedNames");
            if (definedNames.IsNone) {
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, workbook.CreateElement(ns, "definedNames"));
                definedNames = workbook.Child(ns, "definedNames");
            }

            return definedNames;
        }

        private static void PreflightReferencedDefinedNamesFromSource(
            ExcelDocument sourceDocument,
            IReadOnlyList<ExcelSheet> sourceSheets,
            DefinedNameCopyBudget budget,
            bool layoutFormulasOnly = false) {
            var copiedSourceSheetNames = new HashSet<string>(
                sourceSheets.Select(sheet => sheet.Name),
                StringComparer.OrdinalIgnoreCase);
            foreach (ExcelSheet sourceSheet in sourceSheets) {
                IReadOnlyList<OfficeXmlNode> referencedNames = ResolveReferencedDefinedNamesFromSource(
                    sourceDocument,
                    sourceSheet,
                    copiedSourceSheetNames,
                    layoutFormulasOnly);
                foreach (OfficeXmlNode sourceName in referencedNames) {
                    budget.Consume(sourceName.InnerText.Length);
                }

                foreach (OfficeXmlNode printName in GetSourcePrintDefinedNames(sourceDocument, sourceSheet.Name)) {
                    budget.Consume(printName.InnerText.Length);
                }
            }
        }

        private static IReadOnlyList<OfficeXmlNode> ResolveReferencedDefinedNamesFromSource(
            ExcelDocument sourceDocument,
            ExcelSheet sourceSheet,
            ISet<string> copiedSourceSheetNames,
            bool layoutFormulasOnly) {
            OfficeXmlNode sourceWorkbook = ExcelPartRef.Workbook(sourceDocument).Root;
            if (sourceWorkbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode sourceDefinedNames = sourceWorkbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
            if (sourceDefinedNames.IsNone) {
                return Array.Empty<OfficeXmlNode>();
            }

            List<string> formulaTexts = (layoutFormulasOnly
                ? CollectLayoutFormulaTexts(ExcelPartRef.Worksheet(sourceSheet))
                : CollectFormulaTexts(sourceSheet)).ToList();
            // Every route copies the print area and titles, so names they use (a dynamic print area) come along too.
            formulaTexts.AddRange(GetSourcePrintDefinedNames(sourceDocument, sourceSheet.Name).Select(name => name.InnerText));
            if (formulaTexts.Count == 0) {
                return Array.Empty<OfficeXmlNode>();
            }

            var sourceSheetNamesByPosition = sourceDocument.GetSheetNamesByPosition();
            List<OfficeXmlNode> sourceNames = sourceDefinedNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                .Where(name => !string.IsNullOrWhiteSpace(name.Attribute("name"))
                    && !name.Attribute("name")!.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                .ToList();
            var sourceNamesByName = sourceNames
                .GroupBy(name => name.Attribute("name")!, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);
            var pendingNames = new Queue<DefinedNameReference>();
            var queuedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string formulaText in formulaTexts) {
                EnqueueReferencedDefinedNames(
                    formulaText,
                    sourceSheet.Name,
                    sourceNamesByName,
                    queuedNames,
                    pendingNames);
            }

            var resolvedNames = new List<OfficeXmlNode>();
            var copiedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            while (pendingNames.Count > 0) {
                DefinedNameReference reference = pendingNames.Dequeue();
                List<OfficeXmlNode> candidates = sourceNamesByName[reference.Name];
                bool hasLocalNameInContext = candidates.Any(candidate =>
                    candidate.UInt32Attribute("localSheetId") is uint candidateScope
                    && sourceSheetNamesByPosition.TryGetValue((ushort)candidateScope, out string? candidateOwner)
                    && string.Equals(candidateOwner, reference.ContextSheetName, StringComparison.OrdinalIgnoreCase));
                foreach (OfficeXmlNode sourceName in candidates) {
                    string name = sourceName.Attribute("name")!;
                    uint? localSheetId = sourceName.UInt32Attribute("localSheetId");
                    string dependencyContext = reference.ContextSheetName;
                    if (localSheetId == null) {
                        if (reference.ExplicitSheetName != null || hasLocalNameInContext) {
                            continue;
                        }
                    } else {
                        if (!sourceSheetNamesByPosition.TryGetValue((ushort)localSheetId.Value, out string? localOwner)) {
                            continue;
                        }

                        string requiredOwner = reference.ExplicitSheetName ?? reference.ContextSheetName;
                        if (!string.Equals(localOwner, requiredOwner, StringComparison.OrdinalIgnoreCase)) {
                            continue;
                        }

                        dependencyContext = localOwner;
                    }

                    string copyKey = name + "|" + (localSheetId?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);
                    if (!copiedNames.Add(copyKey)) {
                        continue;
                    }

                    if (localSheetId != null
                        && (!sourceSheetNamesByPosition.TryGetValue((ushort)localSheetId.Value, out string? copiedOwner)
                            || !copiedSourceSheetNames.Contains(copiedOwner))) {
                        continue;
                    }

                    resolvedNames.Add(sourceName);
                    string text = sourceName.InnerText;
                    if (!string.IsNullOrEmpty(text)) {
                        EnqueueReferencedDefinedNames(
                            text,
                            dependencyContext,
                            sourceNamesByName,
                            queuedNames,
                            pendingNames);
                    }
                }
            }

            return resolvedNames;
        }

        private static void EnqueueReferencedDefinedNames(
            string formula,
            string contextSheetName,
            IReadOnlyDictionary<string, List<OfficeXmlNode>> sourceNamesByName,
            ISet<string> queuedNames,
            Queue<DefinedNameReference> pendingNames) {
            // Tokens come from the formula tokenizer, so text inside string literals such as an inline list
            // "Red,Green" never counts as a name reference.
            foreach ((string name, string? sheetName) in ReadDefinedNameTokens(formula)) {
                if (!sourceNamesByName.ContainsKey(name)) {
                    continue;
                }

                var reference = new DefinedNameReference(name, contextSheetName, sheetName);
                if (queuedNames.Add(reference.Key)) {
                    pendingNames.Enqueue(reference);
                }
            }
        }

        private readonly struct DefinedNameReference {
            internal DefinedNameReference(string name, string contextSheetName, string? explicitSheetName) {
                Name = name;
                ContextSheetName = contextSheetName;
                ExplicitSheetName = explicitSheetName;
            }

            internal string Name { get; }

            internal string ContextSheetName { get; }

            internal string? ExplicitSheetName { get; }

            internal string Key => ContextSheetName + "|" + (ExplicitSheetName ?? string.Empty) + "|" + Name;
        }

        private sealed class DefinedNameCopyBudget {
            private readonly int _maximumNames;
            private readonly int _maximumCharacters;
            private int _copiedNames;
            private long _copiedCharacters;

            internal DefinedNameCopyBudget(int maximumNames, int maximumCharacters) {
                _maximumNames = maximumNames;
                _maximumCharacters = maximumCharacters;
            }

            internal void Consume(int characters) {
                if (_copiedNames >= _maximumNames) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDefinedNames", _maximumNames, message: $"Worksheet copy exceeds the configured defined-name limit of {_maximumNames}.");
                }

                long totalCharacters = _copiedCharacters + characters;
                if (totalCharacters > _maximumCharacters) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDefinedNameCharacters", _maximumCharacters, message: $"Worksheet copy exceeds the configured defined-name character limit of {_maximumCharacters}.");
                }

                _copiedNames++;
                _copiedCharacters = totalCharacters;
            }
        }

        /// <summary>The workbook's <c>sheet</c> entries, in tab order.</summary>
        private List<OfficeXmlNode> ReadWorkbookSheetEntries() {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode sheets = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets");
            return sheets.IsNone ? new List<OfficeXmlNode>() : sheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet").ToList();
        }

        private Dictionary<ushort, string> GetSheetNamesByPosition() {
            var names = new Dictionary<ushort, string>();
            ushort position = 0;
            foreach (OfficeXmlNode sheet in ReadWorkbookSheetEntries()) {
                string? name = sheet.Attribute("name");
                if (!string.IsNullOrEmpty(name)) {
                    names[position] = name!;
                }

                position++;
            }

            return names;
        }

        private bool TryGetSheetPositionIndexByName(string sheetName, out ushort position) {
            position = 0;
            foreach (OfficeXmlNode sheet in ReadWorkbookSheetEntries()) {
                if (string.Equals(sheet.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }

                position++;
            }

            return false;
        }

        /// <summary>
        /// Collects the formulas a values copy keeps: conditional-format and data-validation rules. Cell and table
        /// formulas are not copied in values mode, so the names they use are not needed.
        /// </summary>
        /// <remarks>A worksheet that is not loaded is streamed, so a values copy never loads the source cells.</remarks>
        private static List<string> CollectLayoutFormulaTexts(ExcelPartRef worksheetPart) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            var formulas = new List<string>();
            if (worksheetPart.IsRootLoaded) {
                OfficeXmlNode worksheet = worksheetPart.Root;
                if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
                foreach (OfficeXmlNode container in worksheet.Children(ns, "conditionalFormatting").ToList()
                    .Concat(worksheet.Children(ns, "dataValidations").ToList())) {
                    AddLayoutFormulaTexts(container, formulas);
                }

                return formulas;
            }

            using Stream stream = worksheetPart.OpenRead();
            foreach (OfficeXmlNode container in ReadTopLevelWorksheetElements(stream, name => name is "conditionalFormatting" or "dataValidations")) {
                AddLayoutFormulaTexts(container, formulas);
            }

            return formulas;
        }

        /// <summary>
        /// Streams a worksheet part and parses the SpreadsheetML children of its root that <paramref name="include"/>
        /// selects by local name, without reading the cells.
        /// </summary>
        private static IEnumerable<OfficeXmlNode> ReadTopLevelWorksheetElements(Stream stream, Func<string, bool> include) {
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            });
            bool hasCurrent = reader.Read();
            while (hasCurrent) {
                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1
                    && OfficeXmlNamespaces.TryGetKnownId(reader.NamespaceURI, out int namespaceId)
                    && namespaceId == OfficeXmlNamespaces.SpreadsheetML
                    && include(reader.LocalName)) {
                    yield return ExcelGridMarkup.Parse(reader.ReadOuterXml());
                    hasCurrent = !reader.EOF;
                    continue;
                }

                hasCurrent = reader.Read();
            }
        }

        private static void AddLayoutFormulaTexts(OfficeXmlNode container, List<string> formulas) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode formula in ExcelWorksheetMarkupScan.SelfAndDescendants(container).Skip(1)) {
                if (formula.Is(ns, "formula") || formula.Is(ns, "formula1") || formula.Is(ns, "formula2")) {
                    string text = formula.InnerText;
                    if (!string.IsNullOrEmpty(text)) formulas.Add(text);
                }
            }

            formulas.AddRange(FormulaThresholds(container).Select(threshold => threshold.Attribute("val")!));
        }

        /// <summary>Color-scale, data-bar and icon-set thresholds whose value is a formula.</summary>
        private static IEnumerable<OfficeXmlNode> FormulaThresholds(OfficeXmlNode root) =>
            root.Descendants(OfficeXmlNamespaces.SpreadsheetML, "cfvo")
                .Where(threshold => threshold.Attribute("type") == "formula"
                    && !string.IsNullOrEmpty(threshold.Attribute("val")));

        /// <summary>
        /// Reports whether the rules a values copy keeps, or the defined names they use, refer to another workbook.
        /// </summary>
        private static bool ValuesCopyRulesReferenceExternalWorkbooks(ExcelDocument sourceDocument, IReadOnlyList<ExcelSheet> sourceSheets) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            if (!ExcelPartRef.Workbook(sourceDocument).Root.Child(ns, "externalReferences").Child(ns, "externalReference").Exists) {
                return false;
            }

            var copiedSourceSheetNames = new HashSet<string>(sourceSheets.Select(sheet => sheet.Name), StringComparer.OrdinalIgnoreCase);
            foreach (ExcelSheet sourceSheet in sourceSheets) {
                if (CollectLayoutFormulaTexts(ExcelPartRef.Worksheet(sourceSheet)).Any(ContainsExternalWorkbookReference)
                    || GetSourcePrintDefinedNames(sourceDocument, sourceSheet.Name).Any(name => ContainsExternalWorkbookReference(name.InnerText))) {
                    return true;
                }

                foreach (OfficeXmlNode name in ResolveReferencedDefinedNamesFromSource(sourceDocument, sourceSheet, copiedSourceSheetNames, layoutFormulasOnly: true)) {
                    if (ContainsExternalWorkbookReference(name.InnerText)) {
                        return true;
                    }
                }
            }

            return false;
        }

        /// <summary>
        /// Applies the package-mode rule for external workbook links to a values copy: rules that use them are refused
        /// unless the caller opts in, and are then copied with their links and remapped indexes.
        /// </summary>
        /// <returns>The source-to-target external link index map, empty when nothing needs remapping.</returns>
        private IReadOnlyDictionary<int, int> PrepareValuesCopyExternalWorkbookReferences(
            ExcelDocument sourceDocument,
            IReadOnlyList<ExcelSheet> sourceSheets,
            bool copyExternalWorkbookReferences) {
            if (ReferenceEquals(sourceDocument, this) || !ValuesCopyRulesReferenceExternalWorkbooks(sourceDocument, sourceSheets)) {
                return new Dictionary<int, int>();
            }

            if (!copyExternalWorkbookReferences) {
                throw new InvalidOperationException(
                    "Values-mode worksheet copy refuses conditional formats, data validations and defined names that reference external workbooks unless CopyExternalWorkbookReferences is enabled explicitly.");
            }

            return Locking.ExecuteWrite(EnsureLock(), () => CopyExternalWorkbookReferencesFromSource(sourceDocument));
        }

        private static IEnumerable<string> CollectFormulaTexts(ExcelSheet sheet) {
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(sheet);
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(sheet.GetOrCreateSheetData())) {
                if (!string.IsNullOrEmpty(formula.Text)) {
                    yield return formula.Text!;
                }
            }

            foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet)) {
                string text = formula.InnerText;
                if (!string.IsNullOrEmpty(text)) {
                    yield return text;
                }
            }

            foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) {
                yield return threshold.Attribute("val")!;
            }

            foreach (OfficeXmlNode formula in OfficeFormulaElements(worksheet)) {
                string text = formula.InnerText;
                if (!string.IsNullOrEmpty(text)) {
                    yield return text;
                }
            }

            ExcelPartRef drawings = worksheetPart.Drawings;
            if (drawings.Exists) {
                foreach (ExcelPartRef part in ChartParts(drawings)) {
                    OfficeXmlNode root = part.Root;
                    if (root.IsNone) continue;
                    foreach (OfficeXmlNode formula in ChartFormulaElements(root)) {
                        string text = formula.InnerText;
                        if (!string.IsNullOrEmpty(text)) yield return text;
                    }
                }
            }

            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                if (table.IsNone) {
                    continue;
                }

                foreach (OfficeXmlNode formula in TableFormulaElements(table)) {
                    string text = formula.InnerText;
                    if (!string.IsNullOrEmpty(text)) {
                        yield return text;
                    }
                }
            }
        }

    }
}
