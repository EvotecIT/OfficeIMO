using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

using OfficeIMO.Excel.LegacyXls.Biff;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsExternSheetTable {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int Relationships = OfficeXmlNamespaces.Relationships;
        private const string ExternalLinkPathRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

        private ushort[]? _preservedSheetIndexes;
        private readonly Dictionary<string, ushort> _rangeIndexes;
        private readonly Dictionary<string, ushort> _externalSheetIndexes;
        private readonly Dictionary<string, ExternalNameIndex> _externalNameIndexes;
        private readonly IReadOnlyList<string> _linkTargets;

        private LegacyXlsExternSheetTable(
            string[] sheetNames,
            Dictionary<string, ushort> rangeIndexes,
            Dictionary<string, ushort> externalSheetIndexes,
            Dictionary<string, ExternalNameIndex> externalNameIndexes,
            IReadOnlyList<SupportingLinkRecord> supportingLinkRecords,
            byte[] payload,
            IReadOnlyList<string>? linkTargets = null) {
            _linkTargets = linkTargets ?? Array.Empty<string>();
            SheetNames = sheetNames ?? throw new ArgumentNullException(nameof(sheetNames));
            _rangeIndexes = rangeIndexes ?? throw new ArgumentNullException(nameof(rangeIndexes));
            _externalSheetIndexes = externalSheetIndexes ?? throw new ArgumentNullException(nameof(externalSheetIndexes));
            _externalNameIndexes = externalNameIndexes ?? throw new ArgumentNullException(nameof(externalNameIndexes));
            SupportingLinkRecords = supportingLinkRecords ?? throw new ArgumentNullException(nameof(supportingLinkRecords));
            Payload = payload ?? throw new ArgumentNullException(nameof(payload));
        }

        internal static LegacyXlsExternSheetTable Empty { get; } = new(
            Array.Empty<string>(),
            new Dictionary<string, ushort>(StringComparer.Ordinal),
            new Dictionary<string, ushort>(StringComparer.OrdinalIgnoreCase),
            new Dictionary<string, ExternalNameIndex>(StringComparer.OrdinalIgnoreCase),
            Array.Empty<SupportingLinkRecord>(),
            Array.Empty<byte>());

        /// <summary>Position of each Analysis ToolPak function the workbook calls, in the external names of the add-in book.</summary>
        private Dictionary<string, ExternalNameIndex> AddInFunctions { get; init; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The reference that formulas use for names of other sheets, or null when the workbook has none.</summary>
        internal ushort? SheetNameReference { get; private init; }

        internal string[] SheetNames { get; }

        internal IReadOnlyList<SupportingLinkRecord> SupportingLinkRecords { get; }

        internal byte[] Payload { get; }

        // addInFunctions adds a name for each Analysis ToolPak function; only a new .xls workbook calls them that way.
        internal static LegacyXlsExternSheetTable Create(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, bool addInFunctions = false) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sheets);

            string[] sheetNames = sheets.Select(sheet => sheet.Name).ToArray();
            IReadOnlyList<ExternalWorkbookReference> externalReferences = CollectExternalWorkbookReferences(document, sheets, out IReadOnlyList<string> linkTargets);
            var supportingLinkRecords = new List<SupportingLinkRecord>();
            if (sheets.Count > 0) {
                supportingLinkRecords.Add(new SupportingLinkRecord(0x01ae, BuildSelfSupBookPayload(checked((ushort)sheets.Count))));
            }

            if (externalReferences.Count > 0) {
                for (int i = 0; i < externalReferences.Count; i++) {
                    externalReferences[i].SetSupBookIndex(checked((ushort)(i + 1)));
                    supportingLinkRecords.Add(new SupportingLinkRecord(0x01ae, BuildExternalWorkbookSupBookPayload(externalReferences[i])));
                    uint oneBasedExternalNameIndex = 1;
                    foreach (ExternalDefinedNameReference externalName in externalReferences[i].ExternalNames) {
                        externalReferences[i].SetExternalNameIndex(externalName, oneBasedExternalNameIndex++);
                        supportingLinkRecords.Add(new SupportingLinkRecord(0x0023, BuildExternalNamePayload(
                            externalName.Name,
                            externalReferences[i].GetOneBasedSheetIndex(externalName.SheetName))));
                    }
                }
            }

            var entries = new List<ExternSheetEntry>(sheets.Count + externalReferences.Sum(reference => reference.SheetNames.Count + (reference.ExternalNames.Count > 0 ? 1 : 0)));
            var rangeIndexes = new Dictionary<string, ushort>(StringComparer.Ordinal);
            var externalSheetIndexes = new Dictionary<string, ushort>(StringComparer.OrdinalIgnoreCase);
            var externalNameIndexes = new Dictionary<string, ExternalNameIndex>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sheets.Count; i++) {
                entries.Add(new ExternSheetEntry(0, checked((ushort)i), checked((ushort)i)));
            }

            foreach ((int firstSheetIndex, int lastSheetIndex) in EnumerateFormulaSheetRanges(document, sheets)) {
                string key = CreateRangeKey(firstSheetIndex, lastSheetIndex);
                if (rangeIndexes.ContainsKey(key)) {
                    continue;
                }

                ushort externSheetIndex = checked((ushort)entries.Count);
                rangeIndexes[key] = externSheetIndex;
                entries.Add(new ExternSheetEntry(0, checked((ushort)firstSheetIndex), checked((ushort)lastSheetIndex)));
            }

            foreach (ExternalWorkbookReference externalReference in externalReferences) {
                for (int sheetIndex = 0; sheetIndex < externalReference.SheetNames.Count; sheetIndex++) {
                    ushort externSheetIndex = checked((ushort)entries.Count);
                    externalSheetIndexes[CreateExternalSheetKey(externalReference.Target, externalReference.SheetNames[sheetIndex])] = externSheetIndex;
                    entries.Add(new ExternSheetEntry(
                        externalReference.SupBookIndex,
                        checked((ushort)sheetIndex),
                        checked((ushort)sheetIndex)));
                }

                if (externalReference.ExternalNames.Count > 0) {
                    ushort externSheetIndex = checked((ushort)entries.Count);
                    entries.Add(new ExternSheetEntry(externalReference.SupBookIndex, 0, 0));
                    foreach (ExternalDefinedNameReference externalName in externalReference.ExternalNames) {
                        externalNameIndexes[CreateExternalNameKey(externalReference.Target, externalName.SheetName, externalName.Name)] = new ExternalNameIndex(
                            externSheetIndex,
                            externalReference.GetExternalNameIndex(externalName));
                    }
                }
            }

            var addInFunctionIndexes = new Dictionary<string, ExternalNameIndex>(StringComparer.OrdinalIgnoreCase);
            if (addInFunctions) {
                AddAddInFunctions(document, sheets, supportingLinkRecords, entries, addInFunctionIndexes);
            }

            // Excel refers to a name of another sheet through a reference without a sheet, and the name states its sheet.
            ushort? sheetNameReference = null;
            if (addInFunctions && HasSheetNames(document)) {
                const ushort withoutSheet = 0xFFFE;
                sheetNameReference = checked((ushort)entries.Count);
                entries.Add(new ExternSheetEntry(0, withoutSheet, withoutSheet));
            }

            return new LegacyXlsExternSheetTable(sheetNames, rangeIndexes, externalSheetIndexes, externalNameIndexes, supportingLinkRecords, BuildPayload(entries), linkTargets) {
                AddInFunctions = addInFunctionIndexes,
                SheetNameReference = sheetNameReference
            };
        }

        private static bool HasSheetNames(ExcelDocument document) => document.ReadWorkbookMarkup(workbook => workbook.Child(Spreadsheet, "definedNames")
            .Children(Spreadsheet, "definedName").ToList().Any(name => name.HasAttribute("localSheetId")
                && name.Attribute("name")?.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) != true));

        private static void AddAddInFunctions(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets,
            List<SupportingLinkRecord> supportingLinkRecords, List<ExternSheetEntry> entries, Dictionary<string, ExternalNameIndex> indexes) {
            const ushort workbookScope = 0xFFFE;
            ushort externSheetIndex = checked((ushort)entries.Count);
            ushort supBookIndex = checked((ushort)supportingLinkRecords.Count(record => record.RecordType == 0x01ae));
            foreach (string formula in EnumerateFormulaTexts(document, sheets)) {
                foreach (string name in BiffNamedFunctions.EnumerateCalls(formula)) {
                    if (!BiffNamedFunctions.IsAddInFunction(name) || indexes.ContainsKey(name)) continue;
                    if (indexes.Count == 0) {
                        supportingLinkRecords.Add(new SupportingLinkRecord(0x01ae, [0x01, 0x00, 0x01, 0x3a]));
                        entries.Add(new ExternSheetEntry(supBookIndex, workbookScope, workbookScope));
                    }
                    indexes.Add(name, new ExternalNameIndex(externSheetIndex, checked((uint)(indexes.Count + 1))));
                    supportingLinkRecords.Add(new SupportingLinkRecord(0x0023, BuildAddInNamePayload(name.ToUpperInvariant())));
                }
            }
        }

        internal bool TryGetAddInFunctionIndex(string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            bool found = AddInFunctions.TryGetValue(name, out ExternalNameIndex index);
            externSheetIndex = found ? index.ExternSheetIndex : (ushort)0;
            oneBasedNameIndex = found ? index.OneBasedNameIndex : 0;
            return found;
        }

        internal static LegacyXlsExternSheetTable CreateDirectTabular(string sheetName) {
            ArgumentException.ThrowIfNullOrEmpty(sheetName);
            return CreateStreaming([sheetName]);
        }

        /// <summary>Creates the self-reference table for worksheets with no external links, or the table that their streamed formulas use.</summary>
        internal static LegacyXlsExternSheetTable CreateStreaming(IReadOnlyList<string> sheetNames, ExcelStreamingFormulaReferences? references = null) {
            var supportingLinks = new List<SupportingLinkRecord> { new(0x01ae, BuildSelfSupBookPayload(checked((ushort)sheetNames.Count))) };
            var entries = new List<ExternSheetEntry>(sheetNames.Count);
            if (references?.HasReferences == true) {
                const ushort workbookScope = 0xFFFE;
                // A deleted sheet is -1, which formulas show as #REF!.
                foreach ((int First, int Last)? sheets in references.Resolve(sheetNames))
                    entries.Add(sheets is (int first, int last) ? new ExternSheetEntry(0, unchecked((ushort)first), unchecked((ushort)last))
                        : new ExternSheetEntry(1, workbookScope, workbookScope));
                if (references.AddInFunctions.Count != 0) {
                    supportingLinks.Add(new SupportingLinkRecord(0x01ae, [0x01, 0x00, 0x01, 0x3a]));
                    foreach (string function in references.AddInFunctions) supportingLinks.Add(new SupportingLinkRecord(0x0023, BuildAddInNamePayload(function)));
                }
            } else {
                for (int i = 0; i < sheetNames.Count; i++) entries.Add(new ExternSheetEntry(0, checked((ushort)i), checked((ushort)i)));
            }
            return new LegacyXlsExternSheetTable(
                sheetNames.ToArray(),
                new Dictionary<string, ushort>(StringComparer.Ordinal),
                new Dictionary<string, ushort>(StringComparer.OrdinalIgnoreCase),
                new Dictionary<string, ExternalNameIndex>(StringComparer.OrdinalIgnoreCase),
                supportingLinks,
                BuildPayload(entries));
        }

        internal static bool SupportsDeclaredExternalWorkbookLinks(ExcelPartRef workbookPart, out string? reason) {
            return TryCollectDeclaredExternalWorkbookReferences(
                workbookPart,
                new Dictionary<string, ExternalWorkbookReference>(StringComparer.OrdinalIgnoreCase),
                new List<string>(),
                out reason);
        }

        internal bool TryGetSheetIndex(string sheetName, out ushort externSheetIndex) {
            externSheetIndex = 0;
            if (string.IsNullOrWhiteSpace(sheetName)) {
                return false;
            }

            if (TryParseExternalSheetName(sheetName, out string? externalTarget, out string? externalSheetName)) {
                return _externalSheetIndexes.TryGetValue(CreateExternalSheetKey(ResolveLinkNumber(externalTarget!, _linkTargets), externalSheetName!), out externSheetIndex);
            }

            int sheetIndex = SheetNameLookup.IndexOf(SheetNames, sheetName);
            if (sheetIndex < 0) return false;
            externSheetIndex = _preservedSheetIndexes == null ? checked((ushort)sheetIndex) : _preservedSheetIndexes[sheetIndex];
            return true;
        }

        internal bool TryGetSheetRangeIndex(string firstSheetName, string lastSheetName, out ushort externSheetIndex) {
            externSheetIndex = 0;
            if (!TryFindSheetIndex(firstSheetName, out int firstSheetIndex)
                || !TryFindSheetIndex(lastSheetName, out int lastSheetIndex)
                || lastSheetIndex < firstSheetIndex) {
                return false;
            }

            if (firstSheetIndex == lastSheetIndex) {
                externSheetIndex = _preservedSheetIndexes == null ? checked((ushort)firstSheetIndex) : _preservedSheetIndexes[firstSheetIndex];
                return true;
            }

            return _rangeIndexes.TryGetValue(CreateRangeKey(firstSheetIndex, lastSheetIndex), out externSheetIndex);
        }

        internal bool TryGetExternalNameIndex(string target, string? sheetName, string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            externSheetIndex = 0;
            oneBasedNameIndex = 0;
            if (string.IsNullOrWhiteSpace(target) || string.IsNullOrWhiteSpace(name)) {
                return false;
            }

            if (!_externalNameIndexes.TryGetValue(CreateExternalNameKey(target, sheetName, name), out ExternalNameIndex index)) {
                return false;
            }

            externSheetIndex = index.ExternSheetIndex;
            oneBasedNameIndex = index.OneBasedNameIndex;
            return true;
        }

        private static IReadOnlyList<ExternalWorkbookReference> CollectExternalWorkbookReferences(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets,
            out IReadOnlyList<string> linkTargets) {
            var references = new Dictionary<string, ExternalWorkbookReference>(StringComparer.OrdinalIgnoreCase);
            var declaredTargets = new List<string>();
            linkTargets = declaredTargets;
            if (!TryCollectDeclaredExternalWorkbookReferences(ExcelPartRef.Workbook(document), references, declaredTargets, out string? reason)) {
                // Formulas that refer to the links left out keep their cached results.
                LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.ExternalLink, null,
                    $"Native XLS saving does not yet support {reason ?? "external workbook link metadata"}. Save as .xlsx or remove this feature before saving as .xls.");
                references.Clear();
                declaredTargets.Clear();
            }

            foreach (string formulaText in EnumerateFormulaTexts(document, sheets)) {
                foreach (string sheetName in EnumerateExternalSheetNames(formulaText)) {
                    if (!TryParseExternalSheetName(sheetName, out string? target, out string? externalSheetName)) {
                        continue;
                    }

                    target = ResolveLinkNumber(target!, declaredTargets);

                    if (!references.TryGetValue(target!, out ExternalWorkbookReference? reference)) {
                        reference = new ExternalWorkbookReference(target!);
                        references[target!] = reference;
                    }

                    reference.AddSheet(externalSheetName!);
                }

                foreach ((string target, string? sheetName, string externalName) in EnumerateExternalDefinedNames(formulaText)) {
                    if (!references.TryGetValue(target, out ExternalWorkbookReference? reference)) {
                        reference = new ExternalWorkbookReference(target);
                        references[target] = reference;
                    }

                    if (!string.IsNullOrWhiteSpace(sheetName)) {
                        reference.AddSheet(sheetName!);
                    }

                    reference.AddExternalName(externalName, sheetName);
                }
            }

            foreach (ExternalWorkbookReference reference in references.Values) {
                if (reference.ExternalNames.Count > 0 && reference.SheetNames.Count == 0) {
                    reference.AddSheet("Sheet1");
                }
            }

            return references.Values.ToArray();
        }

        /// <summary>
        /// The target of link <c>[n]</c> for a stored qualifier such as <c>[1]Sheet1</c>; other targets, which formulas
        /// write by file name, are returned unchanged.
        /// </summary>
        private static string ResolveLinkNumber(string target, IReadOnlyList<string> linkTargets) {
            if (target.Length == 0 || target.Length > 9) return target;
            foreach (char character in target) {
                if (character is < '0' or > '9') return target;
            }
            int index = int.Parse(target, System.Globalization.CultureInfo.InvariantCulture);
            return index >= 1 && index <= linkTargets.Count ? linkTargets[index - 1] : target;
        }

        private static bool TryCollectDeclaredExternalWorkbookReferences(
            ExcelPartRef workbookPart,
            Dictionary<string, ExternalWorkbookReference> references,
            List<string> linkTargets,
            out string? reason) {
            reason = null;
            OfficeXmlNode workbook = workbookPart.Root;
            if (workbook.IsNone) return true;

            var referencedParts = new HashSet<ExcelPartRef>();
            OfficeXmlNode externalReferences = workbook.Child(Spreadsheet, "externalReferences");
            foreach (OfficeXmlNode entry in externalReferences.Children(Spreadsheet, "externalReference")) {
                string? relationshipId = entry.Attribute(Relationships, "id");
                ExcelPartRef externalWorkbookPart = workbookPart.GetPartById(relationshipId);
                if (externalWorkbookPart.Kind != ExcelPartKind.ExternalWorkbook) {
                    reason = "external workbook links";
                    return false;
                }

                referencedParts.Add(externalWorkbookPart);
                if (!TryCollectDeclaredExternalWorkbookReference(externalWorkbookPart, references, linkTargets, out reason)) return false;
            }

            foreach (ExcelPartRef linkedWorkbook in workbookPart.PartsOfKind(ExcelPartKind.ExternalWorkbook)) {
                if (!referencedParts.Contains(linkedWorkbook)) {
                    reason = "external workbook links";
                    return false;
                }
            }

            return true;
        }

        private static bool TryCollectDeclaredExternalWorkbookReference(
            ExcelPartRef externalWorkbookPart,
            Dictionary<string, ExternalWorkbookReference> references,
            List<string> linkTargets,
            out string? reason) {
            reason = null;
            OfficeXmlNode externalLink = externalWorkbookPart.Root;
            if (externalLink.IsNone) {
                reason = "external workbook links";
                return false;
            }

            OfficeXmlNode externalBook = externalLink.Child(Spreadsheet, "externalBook");
            if (externalBook.IsNone || externalLink.Children().ToList().Any(child => !child.Is(Spreadsheet, "externalBook"))) {
                reason = "external workbook link metadata";
                return false;
            }

            // Cached values are left behind: Excel reads the linked workbook again when it opens the XLS file.
            if (externalBook.Children().ToList().Any(child => !child.Is(Spreadsheet, "sheetNames") && !child.Is(Spreadsheet, "definedNames")
                && !child.Is(Spreadsheet, "sheetDataSet"))) {
                reason = "external workbook link metadata";
                return false;
            }

            string? relationshipId = externalBook.Attribute(Relationships, "id");
            if (string.IsNullOrWhiteSpace(relationshipId)) {
                reason = "external workbook links";
                return false;
            }

            var relationship = externalWorkbookPart.GetExternalRelationship(relationshipId!);
            if (relationship == null
                || !string.Equals(relationship.Value.Type, ExternalLinkPathRelationshipType, StringComparison.Ordinal)
                || string.IsNullOrWhiteSpace(relationship.Value.Target.OriginalString)) {
                reason = "external workbook links";
                return false;
            }

            string target = relationship.Value.Target.OriginalString;
            if (!IsValidExternalWorkbookToken(target)) {
                reason = "external workbook links";
                return false;
            }

            linkTargets.Add(target);
            if (!references.TryGetValue(target, out ExternalWorkbookReference? reference)) {
                reference = new ExternalWorkbookReference(target);
                references[target] = reference;
            }

            List<string> sheetNames = new List<string>();
            OfficeXmlNode declaredSheetNames = externalBook.Child(Spreadsheet, "sheetNames");
            if (declaredSheetNames.Exists) {
                foreach (OfficeXmlNode sheetName in declaredSheetNames.Children(Spreadsheet, "sheetName")) {
                    string? value = sheetName.Attribute("val");
                    if (!IsValidExternalSheetToken(value)) {
                        reason = "external workbook sheet names";
                        return false;
                    }

                    sheetNames.Add(value!);
                    reference.AddSheet(value!);
                }
            }

            OfficeXmlNode declaredNames = externalBook.Child(Spreadsheet, "definedNames");
            if (declaredNames.Exists) {
                foreach (OfficeXmlNode definedName in declaredNames.Children(Spreadsheet, "definedName")) {
                    string? name = definedName.Attribute("name");
                    if (!IsValidExternalNameOperand(name ?? string.Empty) || IsBuiltInExternalDefinedName(name!)) {
                        reason = "external workbook defined names";
                        return false;
                    }

                    string? localSheetName = null;
                    if (definedName.Attribute("sheetId") is string rawSheetId) {
                        if (!uint.TryParse(rawSheetId, System.Globalization.NumberStyles.Integer,
                                System.Globalization.CultureInfo.InvariantCulture, out uint sheetId)
                            || sheetId >= sheetNames.Count || sheetId > ushort.MaxValue) {
                            reason = "external workbook defined names";
                            return false;
                        }

                        localSheetName = sheetNames[(int)sheetId];
                    }

                    if (!string.IsNullOrWhiteSpace(localSheetName)) {
                        reference.AddSheet(localSheetName!);
                    }

                    reference.AddExternalName(name!, localSheetName);
                }
            }

            return true;
        }

        internal static IEnumerable<string> EnumerateFormulaTexts(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets) {
            IReadOnlyList<string> definedNames = document.ReadWorkbookMarkup(workbook =>
                workbook.Child(Spreadsheet, "definedNames").Children(Spreadsheet, "definedName")
                    .ToList().Select(name => name.InnerText).ToArray());
            foreach (string formula in definedNames) yield return formula;

            foreach (ExcelSheet sheet in sheets) {
                OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
                if (worksheet.IsNone) continue;
                foreach ((OfficeXmlNode validation, bool extended) in ExcelSheet.EnumerateDataValidationRules(worksheet)) {
                    yield return ExcelSheet.ReadDataValidationFormula(validation, extended, "formula1") ?? string.Empty;
                    yield return ExcelSheet.ReadDataValidationFormula(validation, extended, "formula2") ?? string.Empty;
                }
                foreach (OfficeXmlNode formatting in worksheet.Children(Spreadsheet, "conditionalFormatting")) {
                    foreach (OfficeXmlNode rule in formatting.Children(Spreadsheet, "cfRule")) {
                        foreach (OfficeXmlNode formula in rule.Children(Spreadsheet, "formula")) yield return formula.InnerText;
                    }
                }
                foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(sheet.GetOrCreateSheetData())) {
                    yield return cell.CellFormula?.Text ?? string.Empty;
                }
            }
        }

        private static IEnumerable<(string Target, string? SheetName, string Name)> EnumerateExternalDefinedNames(string formulaText) {
            if (formulaText.IndexOf('[') < 0 || formulaText.IndexOf(']') < 0) {
                yield break;
            }

            foreach ((string target, string sheetName, string name) in EnumerateSheetScopedExternalDefinedNames(formulaText)) {
                yield return (target, sheetName, name);
            }

            bool inStringLiteral = false;
            for (int i = 0; i < formulaText.Length; i++) {
                char ch = formulaText[i];
                if (ch == '"') {
                    if (inStringLiteral && i + 1 < formulaText.Length && formulaText[i + 1] == '"') {
                        i++;
                        continue;
                    }

                    inStringLiteral = !inStringLiteral;
                    continue;
                }

                if (inStringLiteral || ch != '[') {
                    continue;
                }

                int close = formulaText.IndexOf(']', i + 1);
                if (close <= i + 1 || close >= formulaText.Length - 1) {
                    continue;
                }

                string target = formulaText.Substring(i + 1, close - i - 1).Trim();
                if (target.Length == 0 || target.Length > byte.MaxValue) {
                    continue;
                }

                int nameStart = close + 1;
                int nameEnd = nameStart;
                while (nameEnd < formulaText.Length && !IsExternalNameBoundary(formulaText[nameEnd])) {
                    nameEnd++;
                }

                if (nameEnd == nameStart) {
                    continue;
                }

                string name = formulaText.Substring(nameStart, nameEnd - nameStart).Trim();
                if (IsValidExternalNameOperand(name)) {
                    yield return (target, null, name);
                }
            }
        }

        private static IEnumerable<(string Target, string SheetName, string Name)> EnumerateSheetScopedExternalDefinedNames(string formulaText) {
            if (formulaText.IndexOf('!') < 0 || formulaText.IndexOf('[') < 0) {
                yield break;
            }

            foreach (int i in EnumerateReferenceBangs(formulaText)) {
                string sheetToken = ReadSheetTokenBeforeBang(formulaText, i);
                if (sheetToken.Length == 0) {
                    continue;
                }

                string sheetName = UnquoteSheetToken(sheetToken);
                if (!TryParseExternalSheetName(sheetName, out string? target, out string? externalSheetName)) {
                    continue;
                }

                int nameStart = i + 1;
                while (nameStart < formulaText.Length && char.IsWhiteSpace(formulaText[nameStart])) {
                    nameStart++;
                }

                int nameEnd = nameStart;
                while (nameEnd < formulaText.Length && !IsExternalNameBoundary(formulaText[nameEnd])) {
                    nameEnd++;
                }

                if (nameEnd == nameStart) {
                    continue;
                }

                string name = formulaText.Substring(nameStart, nameEnd - nameStart).Trim();
                if (IsValidExternalNameOperand(name)) {
                    yield return (target!, externalSheetName!, name);
                }
            }
        }

        private static IEnumerable<(int FirstSheetIndex, int LastSheetIndex)> EnumerateFormulaSheetRanges(
            ExcelDocument document, IReadOnlyList<ExcelSheet> sheets) =>
            EnumerateFormulaTexts(document, sheets).SelectMany(formula => EnumerateFormulaSheetRanges(formula, sheets));

        private static IEnumerable<(int FirstSheetIndex, int LastSheetIndex)> EnumerateFormulaSheetRanges(string formulaText, IReadOnlyList<ExcelSheet> sheets) {
            if (formulaText.IndexOf('!') < 0) {
                yield break;
            }

            foreach (string sheetRangeName in EnumerateSheetRangeNames(formulaText)) {
                if (TryResolveSheetRange(sheetRangeName, sheets, out int firstSheetIndex, out int lastSheetIndex)) {
                    yield return (firstSheetIndex, lastSheetIndex);
                }
            }
        }

        // A '!' inside a text literal is not a reference, and a double quote inside a quoted sheet name is not a literal.
        private static IEnumerable<int> EnumerateReferenceBangs(string formulaText) {
            bool inStringLiteral = false;
            bool inQuotedSheet = false;
            for (int i = 0; i < formulaText.Length; i++) {
                char ch = formulaText[i];
                if (ch == '"' && !inQuotedSheet) {
                    if (inStringLiteral && i + 1 < formulaText.Length && formulaText[i + 1] == '"') {
                        i++;
                        continue;
                    }

                    inStringLiteral = !inStringLiteral;
                } else if (ch == '\'' && !inStringLiteral) {
                    if (inQuotedSheet && i + 1 < formulaText.Length && formulaText[i + 1] == '\'') {
                        i++;
                        continue;
                    }

                    inQuotedSheet = !inQuotedSheet;
                } else if (ch == '!' && !inStringLiteral && !inQuotedSheet) {
                    yield return i;
                }
            }
        }

        private static IEnumerable<string> EnumerateExternalSheetNames(string formulaText) {
            if (formulaText.IndexOf('!') < 0 || formulaText.IndexOf('[') < 0) {
                yield break;
            }

            foreach (int i in EnumerateReferenceBangs(formulaText)) {
                string sheetToken = ReadSheetTokenBeforeBang(formulaText, i);
                if (sheetToken.Length == 0 || sheetToken.IndexOf('[') < 0 || sheetToken.IndexOf(']') < 0) {
                    continue;
                }

                string sheetName = UnquoteSheetToken(sheetToken);
                if (TryParseExternalSheetName(sheetName, out _, out _)) {
                    yield return sheetName;
                }
            }
        }

        internal static bool TryParseExternalSheetName(string sheetName, out string? target, out string? externalSheetName) {
            target = null;
            externalSheetName = null;
            string trimmed = sheetName.Trim();
            if (trimmed.Length < 4 || trimmed[0] != '[') {
                return false;
            }

            int close = trimmed.IndexOf(']');
            if (close <= 1 || close >= trimmed.Length - 1) {
                return false;
            }

            string parsedTarget = trimmed.Substring(1, close - 1).Trim();
            string parsedSheetName = trimmed.Substring(close + 1).Trim();
            if (parsedTarget.Length == 0
                || parsedSheetName.Length == 0
                || parsedTarget.Length > byte.MaxValue
                || parsedSheetName.Length > byte.MaxValue
                || parsedSheetName.IndexOf('[') >= 0
                || parsedSheetName.IndexOf(']') >= 0
                || parsedSheetName.IndexOf(':') >= 0) {
                return false;
            }

            target = parsedTarget;
            externalSheetName = parsedSheetName;
            return true;
        }

        private static IEnumerable<string> EnumerateSheetRangeNames(string formulaText) {
            for (int i = 0; i < formulaText.Length; i++) {
                if (formulaText[i] != '!') {
                    continue;
                }

                string sheetToken = ReadSheetTokenBeforeBang(formulaText, i);
                if (sheetToken.Length == 0 || sheetToken.IndexOf('[') >= 0 || sheetToken.IndexOf(']') >= 0) {
                    continue;
                }

                string sheetName = UnquoteSheetToken(sheetToken);
                if (sheetName.IndexOf(':') > 0) {
                    yield return sheetName;
                }
            }
        }

        private static string ReadSheetTokenBeforeBang(string formulaText, int bangIndex) {
            int end = bangIndex - 1;
            while (end >= 0 && char.IsWhiteSpace(formulaText[end])) {
                end--;
            }

            if (end < 0) {
                return string.Empty;
            }

            if (formulaText[end] == '\'') {
                int start = FindOpeningQuote(formulaText, end - 1);
                return start >= 0 ? formulaText.Substring(start, end - start + 1).Trim() : string.Empty;
            }

            int tokenStart = end;
            while (tokenStart >= 0 && !IsFormulaSheetTokenBoundary(formulaText[tokenStart])) {
                tokenStart--;
            }

            return formulaText.Substring(tokenStart + 1, end - tokenStart).Trim();
        }

        private static int FindOpeningQuote(string formulaText, int startIndex) {
            for (int i = startIndex; i >= 0; i--) {
                if (formulaText[i] != '\'') {
                    continue;
                }

                bool escapedQuote = i > 0 && formulaText[i - 1] == '\'';
                if (escapedQuote) {
                    i--;
                    continue;
                }

                return i;
            }

            return -1;
        }

        private static bool IsFormulaSheetTokenBoundary(char ch) {
            return char.IsWhiteSpace(ch)
                || ch == '('
                || ch == ')'
                || ch == ','
                || ch == '+'
                || ch == '-'
                || ch == '*'
                || ch == '/'
                || ch == '^'
                || ch == '&'
                || ch == '='
                || ch == '<'
                || ch == '>';
        }

        private static bool IsExternalNameBoundary(char ch) {
            return char.IsWhiteSpace(ch)
                || ch == '('
                || ch == ')'
                || ch == ','
                || ch == '+'
                || ch == '-'
                || ch == '*'
                || ch == '/'
                || ch == '^'
                || ch == '&'
                || ch == '='
                || ch == '<'
                || ch == '>'
                || ch == '{'
                || ch == '}';
        }

        private static bool IsValidExternalNameOperand(string name) {
            return name.Length > 0
                && name.Length <= byte.MaxValue
                && name.IndexOf('!') < 0
                && name.IndexOf(':') < 0
                && name.IndexOf('[') < 0
                && name.IndexOf(']') < 0
                && name.IndexOf('$') < 0;
        }

        private static bool IsValidExternalWorkbookToken(string? target) {
            return !string.IsNullOrWhiteSpace(target)
                && target!.Length <= byte.MaxValue
                && target.IndexOf('[') < 0
                && target.IndexOf(']') < 0;
        }

        private static bool IsValidExternalSheetToken(string? sheetName) {
            return !string.IsNullOrWhiteSpace(sheetName)
                && sheetName!.Length <= byte.MaxValue
                && sheetName.IndexOf('[') < 0
                && sheetName.IndexOf(']') < 0
                && sheetName.IndexOf(':') < 0;
        }

        private static bool IsBuiltInExternalDefinedName(string name) {
            return name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase);
        }

        private static string UnquoteSheetToken(string sheetToken) {
            string trimmed = sheetToken.Trim();
            if (trimmed.Length >= 2 && trimmed[0] == '\'' && trimmed[trimmed.Length - 1] == '\'') {
                return trimmed.Substring(1, trimmed.Length - 2).Replace("''", "'");
            }

            return trimmed;
        }

        private static bool TryResolveSheetRange(
            string sheetRangeName,
            IReadOnlyList<ExcelSheet> sheets,
            out int firstSheetIndex,
            out int lastSheetIndex) {
            firstSheetIndex = -1;
            lastSheetIndex = -1;
            string[] parts = sheetRangeName.Split(':');
            if (parts.Length != 2
                || string.IsNullOrWhiteSpace(parts[0])
                || string.IsNullOrWhiteSpace(parts[1])) {
                return false;
            }

            if (!TryFindSheetIndex(sheets, parts[0], out firstSheetIndex)
                || !TryFindSheetIndex(sheets, parts[1], out lastSheetIndex)
                || lastSheetIndex < firstSheetIndex) {
                return false;
            }

            return true;
        }

        private bool TryFindSheetIndex(string sheetName, out int sheetIndex) {
            sheetIndex = SheetNameLookup.IndexOf(SheetNames, sheetName);
            return sheetIndex >= 0;
        }

        private static bool TryFindSheetIndex(IReadOnlyList<ExcelSheet> sheets, string sheetName, out int sheetIndex) {
            sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static sheet => sheet.Name);
            return sheetIndex >= 0;
        }

        private static string CreateRangeKey(int firstSheetIndex, int lastSheetIndex) {
            return firstSheetIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + "\0"
                + lastSheetIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static string CreateExternalSheetKey(string target, string sheetName) {
            return target + "\0" + sheetName;
        }

        private static string CreateExternalNameKey(string target, string? sheetName, string name) {
            return target + "\0" + (sheetName ?? string.Empty) + "\0" + name;
        }

        private static byte[] BuildSelfSupBookPayload(ushort sheetCount) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, sheetCount);
            WriteUInt16(stream, 0x0401);
            return stream.ToArray();
        }

        private static byte[] BuildExternalWorkbookSupBookPayload(ExternalWorkbookReference reference) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)reference.SheetNames.Count));
            WriteUInt16(stream, checked((ushort)reference.Target.Length));
            WriteUnicodeStringNoCch(stream, reference.Target);
            foreach (string sheetName in reference.SheetNames) {
                WriteUnicodeString(stream, sheetName);
            }

            return stream.ToArray();
        }

        private static byte[] BuildExternalNamePayload(string name, ushort oneBasedSheetIndex) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0);
            WriteUInt16(stream, oneBasedSheetIndex);
            WriteUInt16(stream, 0);
            stream.WriteByte(checked((byte)name.Length));
            WriteUnicodeStringNoCch(stream, name);
            WriteUInt16(stream, 0);
            return stream.ToArray();
        }

        /// <summary>An add-in function name: no flags, no value, and the #REF! formula such a name always has.</summary>
        private static byte[] BuildAddInNamePayload(string name) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, 0);
            stream.WriteByte(checked((byte)name.Length));
            WriteUnicodeStringNoCch(stream, name);
            WriteUInt16(stream, 2);
            stream.WriteByte(0x1c);
            stream.WriteByte(0x17);
            return stream.ToArray();
        }

        private static byte[] BuildPayload(IReadOnlyList<ExternSheetEntry> entries) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)entries.Count));
            foreach (ExternSheetEntry entry in entries) {
                WriteUInt16(stream, entry.SupBookIndex);
                WriteUInt16(stream, entry.FirstSheetIndex);
                WriteUInt16(stream, entry.LastSheetIndex);
            }

            return stream.ToArray();
        }

        private static void WriteUnicodeString(Stream stream, string value) {
            WriteUInt16(stream, checked((ushort)value.Length));
            WriteUnicodeStringNoCch(stream, value);
        }

        private static void WriteUnicodeStringNoCch(Stream stream, string value) {
            stream.WriteByte(1);
            byte[] encoded = System.Text.Encoding.Unicode.GetBytes(value);
            stream.Write(encoded, 0, encoded.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private readonly struct ExternSheetEntry {
            internal ExternSheetEntry(ushort supBookIndex, ushort firstSheetIndex, ushort lastSheetIndex) {
                SupBookIndex = supBookIndex;
                FirstSheetIndex = firstSheetIndex;
                LastSheetIndex = lastSheetIndex;
            }

            internal ushort SupBookIndex { get; }

            internal ushort FirstSheetIndex { get; }

            internal ushort LastSheetIndex { get; }
        }

        internal readonly struct SupportingLinkRecord {
            internal SupportingLinkRecord(ushort recordType, byte[] payload) {
                RecordType = recordType;
                Payload = payload ?? throw new ArgumentNullException(nameof(payload));
            }

            internal ushort RecordType { get; }

            internal byte[] Payload { get; }
        }

        private readonly struct ExternalNameIndex {
            internal ExternalNameIndex(ushort externSheetIndex, uint oneBasedNameIndex) {
                ExternSheetIndex = externSheetIndex;
                OneBasedNameIndex = oneBasedNameIndex;
            }

            internal ushort ExternSheetIndex { get; }

            internal uint OneBasedNameIndex { get; }
        }

        private sealed class ExternalWorkbookReference {
            private readonly List<string> _sheetNames = new List<string>();
            private readonly HashSet<string> _seenSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            private readonly List<ExternalDefinedNameReference> _externalNames = new List<ExternalDefinedNameReference>();
            private readonly HashSet<string> _seenExternalNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, uint> _externalNameIndexes = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);

            internal ExternalWorkbookReference(string target) {
                Target = target;
            }

            internal string Target { get; }

            internal IReadOnlyList<string> SheetNames => _sheetNames;

            internal IReadOnlyList<ExternalDefinedNameReference> ExternalNames => _externalNames;

            internal ushort SupBookIndex { get; private set; }

            internal void AddSheet(string sheetName) {
                if (_seenSheetNames.Add(sheetName)) {
                    _sheetNames.Add(sheetName);
                }
            }

            internal void AddExternalName(string externalName, string? sheetName) {
                string key = CreateExternalNameKey(Target, sheetName, externalName);
                if (_seenExternalNames.Add(key)) {
                    _externalNames.Add(new ExternalDefinedNameReference(externalName, sheetName));
                }
            }

            internal void SetExternalNameIndex(ExternalDefinedNameReference externalName, uint oneBasedNameIndex) {
                _externalNameIndexes[CreateExternalNameKey(Target, externalName.SheetName, externalName.Name)] = oneBasedNameIndex;
            }

            internal uint GetExternalNameIndex(ExternalDefinedNameReference externalName) {
                return _externalNameIndexes[CreateExternalNameKey(Target, externalName.SheetName, externalName.Name)];
            }

            internal ushort GetOneBasedSheetIndex(string? sheetName) {
                if (string.IsNullOrWhiteSpace(sheetName)) {
                    return 0;
                }

                return checked((ushort)(SheetNameLookup.IndexOf(_sheetNames, sheetName!) + 1));
            }

            internal void SetSupBookIndex(ushort supBookIndex) {
                SupBookIndex = supBookIndex;
            }
        }

        private readonly struct ExternalDefinedNameReference {
            internal ExternalDefinedNameReference(string name, string? sheetName) {
                Name = name;
                SheetName = string.IsNullOrWhiteSpace(sheetName) ? null : sheetName;
            }

            internal string Name { get; }

            internal string? SheetName { get; }
        }
    }
}
