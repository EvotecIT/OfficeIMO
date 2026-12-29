using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Lists the worksheet's data validation rules in document order: the standard <c>dataValidations</c> records
        /// first, then the Office 2010 extension records Excel writes for rules that reference other worksheets.
        /// </summary>
        internal static IEnumerable<(OfficeXmlNode Rule, bool Extended)> EnumerateDataValidationRules(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode rule in worksheet.Child(spreadsheet, "dataValidations").Children(spreadsheet, "dataValidation"))
                yield return (rule, false);
            foreach (OfficeXmlNode group in ExtendedDataValidationGroups(worksheet)) {
                foreach (OfficeXmlNode rule in group.Children()) {
                    if (rule.Is(Spreadsheet2010Namespace, "dataValidation")) yield return (rule, true);
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> ExtendedDataValidationGroups(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode extensions in worksheet.Children(spreadsheet, "extLst")) {
                foreach (OfficeXmlNode extension in extensions.Children(spreadsheet, "ext")) {
                    if (!string.Equals(extension.Attribute("uri"), ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)) continue;
                    foreach (OfficeXmlNode group in extension.Children()) {
                        if (group.Is(Spreadsheet2010Namespace, "dataValidations")) yield return group;
                    }
                }
            }
        }

        /// <summary>True for an Office 2010 validation extension that holds nothing but validation records.</summary>
        internal static bool IsDataValidationOnlyExtension(OfficeXmlNode extension) {
            if (!string.Equals(extension.Attribute("uri"), ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)) return false;
            foreach (OfficeXmlNode group in extension.Children()) {
                if (!group.Is(Spreadsheet2010Namespace, "dataValidations")) return false;
                foreach (OfficeXmlNode rule in group.Children()) {
                    if (!rule.Is(Spreadsheet2010Namespace, "dataValidation")) return false;
                }
            }
            return true;
        }

        /// <summary>
        /// Copies an Office 2010 extension rule into a detached rule of the standard shape (sqref attribute, plain
        /// formula text), for writers whose formats keep cross-sheet validation formulas in ordinary records.
        /// Child elements other than the formulas and references are copied too, so writers still see and refuse them.
        /// </summary>
        internal static OfficeXmlNode ToStandardDataValidationForm(OfficeXmlNode extendedRule) {
            OfficeXmlNode standard = extendedRule.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "dataValidation");
            foreach (OfficeXmlAttribute attribute in extendedRule.Attributes()) {
                if (attribute.NamespaceUri.Length == 0) standard.SetAttribute(attribute.LocalName, attribute.Value);
            }
            standard.SetAttribute("sqref", ReadDataValidationReferences(extendedRule, extended: true));
            foreach (OfficeXmlNode child in extendedRule.Children()) {
                if (child.Is(Spreadsheet2010Namespace, "formula1") || child.Is(Spreadsheet2010Namespace, "formula2")) {
                    standard.Append(standard.CreateElement(OfficeXmlNamespaces.SpreadsheetML, child.LocalName))
                        .SetInnerText(child.Child(ExcelFormulaNamespace, "f").InnerText);
                } else if (!child.Is(ExcelFormulaNamespace, "sqref")) {
                    standard.Append(child.Clone());
                }
            }
            return standard;
        }

        internal static string ReadDataValidationReferences(OfficeXmlNode rule, bool extended) =>
            extended ? rule.Child(ExcelFormulaNamespace, "sqref").InnerText : rule.Attribute("sqref") ?? string.Empty;

        internal static string? ReadDataValidationFormula(OfficeXmlNode rule, bool extended, string name) {
            OfficeXmlNode formula = extended ? rule.Child(Spreadsheet2010Namespace, name) : rule.Child(OfficeXmlNamespaces.SpreadsheetML, name);
            if (formula.IsNone) return null;
            return XlsbFutureFunctions.ExpandLongText(extended ? formula.Child(ExcelFormulaNamespace, "f").InnerText : formula.InnerText);
        }

        internal static ExcelDataValidation ReadDataValidationInfo(OfficeXmlNode rule, bool extended) => new ExcelDataValidation {
            Range = ReadDataValidationReferences(rule, extended),
            Type = ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(rule.Attribute("type") ?? string.Empty, out ExcelDataValidationType type)
                ? type : ExcelDataValidationType.None,
            Operator = ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(rule.Attribute("operator") ?? string.Empty, out ExcelDataValidationOperator op)
                ? op : null,
            AllowBlank = ReadLayoutBoolean(rule, "allowBlank"),
            SuppressDropDown = ReadLayoutBoolean(rule, "showDropDown"),
            ErrorStyle = ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(rule.Attribute("errorStyle") ?? string.Empty, out ExcelDataValidationErrorStyle style)
                ? style : null,
            ShowInputMessage = ReadLayoutBoolean(rule, "showInputMessage"),
            ShowErrorMessage = ReadLayoutBoolean(rule, "showErrorMessage"),
            Formula1 = ReadDataValidationFormula(rule, extended, "formula1"),
            Formula2 = ReadDataValidationFormula(rule, extended, "formula2"),
            PromptTitle = ReadDataValidationText(rule, "promptTitle"),
            Prompt = ReadDataValidationText(rule, "prompt"),
            ErrorTitle = ReadDataValidationText(rule, "errorTitle"),
            Error = ReadDataValidationText(rule, "error")
        };

        /// <summary>
        /// True when a validation formula refers to a worksheet other than <paramref name="ownSheetName"/>. Excel 2007's
        /// schema keeps validation formulas on their own sheet, so Excel writes such rules in the Office 2010 worksheet
        /// extension instead. References qualified with the rule's own sheet name stay in the standard form.
        /// </summary>
        internal static bool RequiresExtendedDataValidation(string? formula, string ownSheetName) {
            if (string.IsNullOrEmpty(formula)) return false;
            string text = formula!;
            int index = 0;
            while (index < text.Length) {
                char character = text[index];
                if (character == '"') {
                    index = SkipQuoted(text, index, '"');
                    continue;
                }

                if (character == '\'') {
                    int end = SkipQuoted(text, index, '\'');
                    if (end < text.Length && text[end] == '!') {
                        string sheet = text.Substring(index + 1, end - index - 2).Replace("''", "'");
                        if (!string.Equals(sheet, ownSheetName, StringComparison.OrdinalIgnoreCase)) return true;
                        end++;
                    }
                    index = end;
                    continue;
                }

                if (character == '!') {
                    int start = index;
                    while (start > 0 && IsBareSheetNameCharacter(text[start - 1])) start--;
                    string sheet = text.Substring(start, index - start);
                    if (!string.Equals(sheet, ownSheetName, StringComparison.OrdinalIgnoreCase)) return true;
                }
                index++;
            }
            return false;
        }

        /// <summary>Returns the index after a quoted run that starts at <paramref name="start"/>; doubled quotes are escapes.</summary>
        private static int SkipQuoted(string text, int start, char quote) {
            int index = start + 1;
            while (index < text.Length) {
                if (text[index] == quote) {
                    if (index + 1 < text.Length && text[index + 1] == quote) {
                        index += 2;
                        continue;
                    }
                    return index + 1;
                }
                index++;
            }
            return index;
        }

        private static bool IsBareSheetNameCharacter(char character) =>
            char.IsLetterOrDigit(character) || character is '_' or '.' or ':' or '[' or ']';

        private bool RequiresExtendedDataValidation(ExcelDataValidation rule) =>
            rule.Type == ExcelDataValidationType.List && rule.Formula1?.TrimStart('=').Length > MaxDataValidationFormulaLength + 2
                && XlsbFutureFunctions.TryReadTextConstant(rule.Formula1, out _)
            || RequiresExtendedDataValidation(rule.Formula1, Name) || RequiresExtendedDataValidation(rule.Formula2, Name);

        /// <summary>Tells why Excel refuses a list source, or gives null. A file that has such a rule keeps it, but no other format gets it.</summary>
        internal static string? ReadRefusedListReason(string? formula) {
            if (formula == null) return null;
            if (XlsbFutureFunctions.TryReadTextConstant(formula, out string text)) {
                int length = text.Length + text.Count(static character => character == '"');
                return length <= MaxValidationListLength ? null
                    : $"Excel keeps at most {MaxValidationListLength} characters in a typed list, commas included, and this one has {length}. Put the choices in cells and use that range.";
            }
            return IsCalculatedRange(formula) ? "Excel doesn't accept a range between the results of functions, such as INDEX(...):INDEX(...), as a list source. Define a name for it and use the name." : null;
        }

        private static bool IsCalculatedRange(string formula) => FindTopLevel(formula, ':', out bool hasCall) && hasCall;

        /// <summary>Moves a range between the results of functions to a defined name, because Excel only accepts it there as a list source.</summary>
        private void NameCalculatedRange(ExcelDataValidation rule) {
            if (rule.Type != ExcelDataValidationType.List || rule.Formula1 is not { } source || !IsCalculatedRange(source)
                || !TryGetRuleOrigin(rule.Range, out var origin)) return;
            rule.Formula1 = NameRuleFormula(source, origin, "ValidationList");
        }

        /// <summary>
        /// Stores the formula of a rule as a new name of this sheet and gives that name. Rules with the same source share one
        /// when the names given so far are passed, by formula.
        /// </summary>
        private string NameRuleFormula(string source, (int Row, int Column) origin, string prefix, Dictionary<string, string>? names = null) {
            // A name counts its relative references from A1. It belongs to this sheet, so that the names defined only here resolve.
            source = QualifyReferences(RebaseRuleFormula(source.Trim().TrimStart('='), origin, (1, 1)), Name);
            if (names != null && names.TryGetValue(source, out string? known)) return known;
            IReadOnlyDictionary<string, string> own = _excelDocument.GetNamedRangeMap(this), shared = _excelDocument.GetNamedRangeMap();
            int number = 1;
            while (own.ContainsKey(prefix + number) || shared.ContainsKey(prefix + number)) number++;
            _excelDocument.SetNamedFormula(prefix + number, source, this, save: false);
            names?.Add(source, prefix + number);
            return prefix + number;
        }

        /// <summary>
        /// Whether a .xls rule can hold the formula only through a name, because it refers to another sheet or workbook.
        /// A list may refer to an area of another sheet by itself, but Excel drops such a rule when it saves the file again.
        /// </summary>
        internal static bool NeedsNameInXls(string? formula) {
            if (formula == null || formula.IndexOf('!') < 0 && formula.IndexOf('[') < 0) return false;
            string text = formula.Trim().TrimStart('=');
            ExcelFormulaSyntaxNode? previous = null;
            foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(text).Nodes) {
                // [Other.xlsx]Name is read as a bracketed part and a name.
                if (node is ExcelFormulaNameSyntax name && (name.Name.IndexOf('!') >= 0 || previous is ExcelFormulaStructuredReferenceSyntax { TableName: null })
                    || node is ExcelFormulaReferenceSyntax { Reference.IsQualified: true }) return true;
                previous = node;
            }
            return false;
        }

        /// <summary>Moves the rule formulas that .xls records can't hold to names of this sheet.</summary>
        internal void NameRuleFormulasForXls() {
            const int rows = LegacyXls.Write.LegacyXlsWriter.Biff8MaxRows, columns = LegacyXls.Write.LegacyXlsWriter.Biff8MaxColumns;
            var names = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(WorksheetMetadataRoot).ToList()) {
                bool isList = rule.Attribute("type") == "list";
                foreach (string part in new[] { "formula1", "formula2" }) {
                    string? formula = ReadDataValidationFormula(rule, extended, part);
                    if (!NeedsNameInXls(formula) || ReadRefusedListReason(isList ? formula : null) != null
                        || !TryGetRuleOrigin(ReadDataValidationReferences(rule, extended), out var origin)) continue;
                    // A name couldn't hold a reference that starts past the .xls sheet either. The rule keeps it and is left out with its reason.
                    if (ExcelFormulaReferenceRewriter.FindReferences(formula!).Any(static match => ExcelFormulaReferenceRewriter.StartsOutside(match.Reference, rows, columns))) continue;
                    formula = ExcelFormulaReferenceRewriter.ClipRanges(formula!, rows, columns);
                    WriteDataValidationFormula(rule, extended, part, NameRuleFormula(formula, origin, isList ? "ValidationList" : "ValidationFormula", names));
                }
            }
            if (names.Count != 0) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
        }

        private static string QualifyReferences(string formula, string sheetName) => ExcelFormulaReferenceRewriter.RewriteReferences(formula,
            reference => reference.Reference.IsQualified ? reference.Text : "'" + sheetName.Replace("'", "''") + "'!" + reference.Text);

        private static void ValidateDataValidationRule(ExcelDataValidation rule, ExcelDataValidation current) {
            if (!Enum.IsDefined(typeof(ExcelDataValidationType), rule.Type)) {
                throw new ArgumentException($"'{rule.Type}' is not a data validation type.", nameof(rule));
            }
            if (rule.Operator is { } op && !Enum.IsDefined(typeof(ExcelDataValidationOperator), op)) {
                throw new ArgumentException($"'{op}' is not a data validation operator.", nameof(rule));
            }
            if (rule.ErrorStyle is { } style && !Enum.IsDefined(typeof(ExcelDataValidationErrorStyle), style)) {
                throw new ArgumentException($"'{style}' is not a data validation error style.", nameof(rule));
            }
            string? source = rule.Formula1;
            bool changed = rule.Type != current.Type || source != current.Formula1;
            bool typedList = rule.Type == ExcelDataValidationType.List && source != null && XlsbFutureFunctions.TryReadTextConstant(source, out _);
            if (changed && typedList && ReadRefusedListReason(source) is { } reason) throw new ArgumentException(reason, nameof(rule));
            if (changed && !typedList && source?.Length > MaxDataValidationFormulaLength
                || rule.Formula2 != current.Formula2 && rule.Formula2?.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException($"A validation formula exceeds Excel's {MaxDataValidationFormulaLength}-character limit.", nameof(rule));
            }
            if (rule.Type == ExcelDataValidationType.None) return;
            if (string.IsNullOrWhiteSpace(rule.Formula1)) {
                throw new ArgumentException($"A '{rule.Type}' data validation needs Formula1.", nameof(rule));
            }
            bool usesOperator = rule.Type is not (ExcelDataValidationType.List or ExcelDataValidationType.Custom);
            bool between = usesOperator && rule.Operator is null or ExcelDataValidationOperator.Between or ExcelDataValidationOperator.NotBetween;
            if (between && string.IsNullOrWhiteSpace(rule.Formula2)) {
                throw new ArgumentException($"A '{rule.Type}' data validation with the '{rule.Operator ?? ExcelDataValidationOperator.Between}' operator needs Formula2.", nameof(rule));
            }
        }

        private static bool SameDataValidationRule(ExcelDataValidation left, ExcelDataValidation right) =>
            left.Type == right.Type
            && left.Operator == right.Operator
            && left.AllowBlank == right.AllowBlank
            && left.SuppressDropDown == right.SuppressDropDown
            && left.ErrorStyle == right.ErrorStyle
            && left.ShowInputMessage == right.ShowInputMessage
            && left.ShowErrorMessage == right.ShowErrorMessage
            && left.Formula1 == right.Formula1
            && left.Formula2 == right.Formula2
            && left.PromptTitle == right.PromptTitle
            && left.Prompt == right.Prompt
            && left.ErrorTitle == right.ErrorTitle
            && left.Error == right.Error;

        /// <summary>Builds a detached rule in the standard or the Office 2010 extension form.</summary>
        private static OfficeXmlNode CreateDataValidationRule(OfficeXmlNode container, ExcelDataValidation rule, string references, bool extended) {
            OfficeXmlNode validation = extended
                ? container.CreateElement(Spreadsheet2010Namespace, "dataValidation", "x14")
                : container.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "dataValidation");
            WriteDataValidationAttributes(validation, rule);
            if (!extended) validation.SetAttribute("sqref", references);
            WriteDataValidationFormula(validation, extended, "formula1", rule.Formula1);
            WriteDataValidationFormula(validation, extended, "formula2", rule.Formula2);
            if (extended) validation.Append(validation.CreateElement(ExcelFormulaNamespace, "sqref", "xm")).SetInnerText(references);
            return validation;
        }

        // The messages are ST_Xstring attributes, so a line break or a literal _x0041_ is stored escaped.
        internal static string? ReadDataValidationText(OfficeXmlNode rule, string name) =>
            rule.Attribute(name) is string value ? Utilities.ExcelSanitizer.DecodeXString(value) : null;

        internal static string? WriteDataValidationText(string? value) =>
            value == null ? null : Utilities.ExcelSanitizer.EncodeAttributeXString(value);

        private static void WriteDataValidationAttributes(OfficeXmlNode validation, ExcelDataValidation rule) {
            validation.SetAttribute("type", rule.Type == ExcelDataValidationType.None ? null : rule.Type.ToOpenXmlToken());
            validation.SetAttribute("errorStyle", rule.ErrorStyle?.ToOpenXmlToken());
            validation.SetAttribute("operator", rule.Operator?.ToOpenXmlToken());
            validation.SetBooleanAttribute("allowBlank", rule.AllowBlank);
            validation.SetBooleanAttribute("showDropDown", rule.SuppressDropDown ? true : null);
            validation.SetBooleanAttribute("showInputMessage", rule.ShowInputMessage ? true : null);
            validation.SetBooleanAttribute("showErrorMessage", rule.ShowErrorMessage ? true : null);
            validation.SetAttribute("errorTitle", WriteDataValidationText(rule.ErrorTitle));
            validation.SetAttribute("error", WriteDataValidationText(rule.Error));
            validation.SetAttribute("promptTitle", WriteDataValidationText(rule.PromptTitle));
            validation.SetAttribute("prompt", WriteDataValidationText(rule.Prompt));
        }

        private static void WriteDataValidationFormula(OfficeXmlNode validation, bool extended, string name, string? formula) {
            OfficeXmlNode existing = extended
                ? validation.Child(Spreadsheet2010Namespace, name)
                : validation.Child(OfficeXmlNamespaces.SpreadsheetML, name);
            if (string.IsNullOrEmpty(formula)) {
                if (existing.Exists) existing.Remove();
                return;
            }

            if (existing.IsNone) {
                existing = extended
                    ? validation.CreateElement(Spreadsheet2010Namespace, name, "x14")
                    : validation.CreateElement(OfficeXmlNamespaces.SpreadsheetML, name);
                // formula1 precedes formula2, and both precede the extension form's xm:sqref.
                OfficeXmlNode first = validation.FirstChild;
                OfficeXmlNode formula1 = extended
                    ? validation.Child(Spreadsheet2010Namespace, "formula1")
                    : validation.Child(OfficeXmlNamespaces.SpreadsheetML, "formula1");
                OfficeXmlNode before = name == "formula1" || formula1.IsNone ? first : formula1.NextSibling;
                existing = validation.InsertBefore(existing, before);
            }

            if (!extended) {
                existing.SetInnerText(formula!);
                return;
            }
            OfficeXmlNode text = existing.Child(ExcelFormulaNamespace, "f");
            if (text.IsNone) text = existing.Append(existing.CreateElement(ExcelFormulaNamespace, "f", "xm"));
            text.SetInnerText(formula![0] == '=' ? formula.Substring(1) : formula);
        }

        private OfficeXmlNode GetOrCreateStandardDataValidations() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode validations = worksheet.Child(ValidationNamespace, "dataValidations");
            if (validations.IsNone) {
                validations = worksheet.CreateElement(ValidationNamespace, "dataValidations");
                InsertDataValidations(worksheet, validations);
            }
            return validations;
        }

        private OfficeXmlNode GetOrCreateExtendedDataValidations() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (OfficeXmlNode group in ExtendedDataValidationGroups(worksheet)) return group;

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode extensions = worksheet.Child(spreadsheet, "extLst");
            if (extensions.IsNone) extensions = worksheet.Append(worksheet.CreateElement(spreadsheet, "extLst"));
            OfficeXmlNode extension = default;
            foreach (OfficeXmlNode candidate in extensions.Children(spreadsheet, "ext")) {
                if (string.Equals(candidate.Attribute("uri"), ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)) {
                    extension = candidate;
                    break;
                }
            }
            if (extension.IsNone) {
                extension = extensions.Append(extensions.CreateElement(spreadsheet, "ext"));
                extension.SetAttribute("uri", ExcelExtensionUris.DataValidation);
                extension.DeclareNamespace("x14", Spreadsheet2010Namespace);
            }
            OfficeXmlNode created = extension.Append(extension.CreateElement(Spreadsheet2010Namespace, "dataValidations", "x14"));
            created.DeclareNamespace("xm", ExcelFormulaNamespace);
            return created;
        }

        /// <summary>Adds a rule in the form Excel uses for its formulas and keeps the container count current.</summary>
        private void AppendDataValidationRule(ExcelDataValidation rule) {
            NameCalculatedRange(rule);
            bool extended = RequiresExtendedDataValidation(rule);
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            WriteLockWorksheetPreparationOnly(() =>
                InsertDataValidationRule(extended, default, validations => CreateDataValidationRule(validations, rule, rule.Range, extended)));
        }

        /// <param name="extended">Whether the rule is in the Office 2010 form.</param>
        /// <param name="settings">The collection whose prompt settings a new one takes, or none.</param>
        /// <param name="create">Gives the detached rule for its collection.</param>
        private void InsertDataValidationRule(bool extended, OfficeXmlNode settings, Func<OfficeXmlNode, OfficeXmlNode> create) {
            OfficeXmlNode validations = extended ? GetOrCreateExtendedDataValidations() : GetOrCreateStandardDataValidations();
            OfficeXmlNode last = validations.LastChild;
            if (last.IsNone && settings.Exists) CopyDataValidationSettings(settings, validations);
            validations.InsertBefore(create(validations), !extended && last.Is(ValidationNamespace, "extLst") ? last : default);
            RecountDataValidations(validations, extended);
        }

        /// <summary>The lists of this sheet that only its own file can keep, because Excel refuses them.</summary>
        internal IReadOnlyList<(OfficeXmlNode Rule, bool Extended, string Reason)> FindRefusedLists() {
            var found = new List<(OfficeXmlNode, bool, string)>();
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(WorksheetMetadataRoot)) {
                if (rule.Attribute("type") == "list" && ReadRefusedListReason(ReadDataValidationFormula(rule, extended, "formula1")) is { } reason) {
                    found.Add((rule, extended, reason));
                }
            }
            return found;
        }

        /// <summary>Removes the lists that Excel refuses for one save. The result puts them back.</summary>
        internal Action RemoveRefusedLists() {
            var removed = new List<(OfficeXmlNode Rule, bool Extended, OfficeXmlNode Settings)>();
            var settings = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            Edit(() => {
                foreach ((OfficeXmlNode rule, bool extended, _) in FindRefusedLists()) {
                    if (!settings.TryGetValue(rule.Parent, out OfficeXmlNode kept)) {
                        kept = rule.CreateElement(ValidationNamespace, "dataValidations");
                        CopyDataValidationSettings(rule.Parent, kept);
                        settings.Add(rule.Parent, kept);
                    }
                    removed.Add((rule.Clone(), extended, kept));
                    rule.Remove();
                }
                RemoveEmptyDataValidationContainers(WorksheetMetadataRoot);
            });
            return () => Edit(() => {
                foreach (var entry in removed) InsertDataValidationRule(entry.Extended, entry.Settings, _ => entry.Rule);
            });

            void Edit(Action edit) => WriteLock(() => {
                edit();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private static void RecountDataValidations(OfficeXmlNode validations, bool extended) {
            uint count = 0U;
            foreach (OfficeXmlNode child in validations.Children()) {
                if (extended ? child.Is(Spreadsheet2010Namespace, "dataValidation") : child.Is(OfficeXmlNamespaces.SpreadsheetML, "dataValidation")) count++;
            }
            validations.SetUInt32Attribute("count", count);
        }

        /// <summary>Removes rule containers that no longer hold a rule, including an emptied Office 2010 extension.</summary>
        private static void RemoveEmptyDataValidationContainers(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode standard = worksheet.Child(spreadsheet, "dataValidations");
            if (standard.Exists) {
                if (standard.Child(spreadsheet, "dataValidation").IsNone) standard.Remove();
                else RecountDataValidations(standard, extended: false);
            }
            foreach (OfficeXmlNode group in ExtendedDataValidationGroups(worksheet).ToList()) {
                bool empty = true;
                foreach (OfficeXmlNode child in group.Children()) {
                    if (child.Is(Spreadsheet2010Namespace, "dataValidation")) {
                        empty = false;
                        break;
                    }
                }
                if (!empty) {
                    RecountDataValidations(group, extended: true);
                    continue;
                }
                OfficeXmlNode extension = group.Parent;
                group.Remove();
                if (extension.FirstChild.IsNone) {
                    OfficeXmlNode extensions = extension.Parent;
                    extension.Remove();
                    if (extensions.FirstChild.IsNone) extensions.Remove();
                }
            }
        }

        /// <summary>Gives a new collection the prompt settings of the one its rules come from.</summary>
        internal static void CopyDataValidationSettings(OfficeXmlNode from, OfficeXmlNode to) {
            foreach (string setting in new[] { "disablePrompts", "xWindow", "yWindow" }) to.SetAttribute(setting, from.Attribute(setting));
        }

        /// <summary>
        /// Rewrites one rule from <paramref name="rule"/>, keeping its cell references. The rule moves between the
        /// standard and the Office 2010 extension form when its formulas start or stop referring to other worksheets.
        /// </summary>
        private void ReplaceDataValidationRule(OfficeXmlNode existing, bool extended, ExcelDataValidation rule) {
            string references = ReadDataValidationReferences(existing, extended);
            if (existing.Attribute("type") != "list" || rule.Formula1 != ReadDataValidationFormula(existing, extended, "formula1")) {
                rule.Range = references;
                NameCalculatedRange(rule);
            }
            bool targetExtended = RequiresExtendedDataValidation(rule);
            if (targetExtended == extended) {
                WriteDataValidationAttributes(existing, rule);
                WriteDataValidationFormula(existing, extended, "formula1", rule.Formula1);
                WriteDataValidationFormula(existing, extended, "formula2", rule.Formula2);
                return;
            }

            InsertDataValidationRule(targetExtended, existing.Parent, validations => CreateDataValidationRule(validations, rule, references, targetExtended));
            existing.Remove();
        }
    }
}
