using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Adds a conditional formatting rule from its editable definition.</summary>
        public ExcelConditionalFormattingInfo AddConditionalFormattingRule(ExcelConditionalFormattingInfo definition) {
            ArgumentNullException.ThrowIfNull(definition);
            string range = ValidateConditionalFormattingRange(definition.Range);
            ValidateConditionalFormattingDefinition(definition, validateFormulas: true, validateVisual: true, validateStyle: true, allowUnknownType: false, updatingExisting: false);
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            ExcelConditionalFormattingInfo? result = null;
            WriteLockWorksheetPreparationOnly(() => {
                _excelDocument.EnsureWorkbookThemeAndStyles();
                bool extended = definition.Source == ExcelConditionalFormattingSource.Office2010Extension;
                OfficeXmlNode parent = extended ? GetOrCreateOffice2010ConditionalFormattings() : WorksheetMetadataRoot;
                OfficeXmlNode container = CreateConditionalElement(parent, "conditionalFormatting", extended);
                OfficeXmlNode rule = container.Append(CreateConditionalElement(container, "cfRule", extended));
                if (extended) rule.SetAttribute("id", BracedGuid());
                SetConditionalOwnerRange(container, range, extended);
                ApplyConditionalFormattingRule(rule, definition, extended, creating: true, replaceFormulas: true, replaceVisual: true, replaceStyle: true);
                OfficeXmlNode attached = extended ? parent.Append(container) : InsertConditionalFormattingMarkup(parent, container);
                _nextConditionalFormattingPriority = 0;
                result = ReadConditionalRuleMarkup(ReadConditionalRuleChildren(attached, extended).First(), range);
            });
            return result!;
        }

        /// <summary>Updates an attached conditional-formatting rule while retaining its unrecognized markup.</summary>
        public void UpdateConditionalFormattingRule(ExcelConditionalFormattingInfo rule) {
            ArgumentNullException.ThrowIfNull(rule);
            string range = ValidateConditionalFormattingRange(rule.Range);
            bool replaceFormulas = !string.Equals(
                rule.ProjectedFormulaSignature, CreateConditionalFormattingFormulaSignature(rule), StringComparison.Ordinal)
                || !string.Equals(rule.ProjectedType, rule.Type, StringComparison.OrdinalIgnoreCase);
            bool replaceVisual = !string.Equals(
                rule.ProjectedVisualSignature, CreateConditionalFormattingVisualSignature(rule), StringComparison.Ordinal);
            bool replaceStyle = !string.Equals(
                rule.ProjectedStyleSignature, CreateConditionalFormattingStyleSignature(rule), StringComparison.Ordinal);
            bool unchangedImportedUnknownType = !IsKnownConditionalFormattingType(rule.Type)
                && string.Equals(rule.ProjectedType, rule.Type, StringComparison.Ordinal);
            ValidateConditionalFormattingDefinition(rule, replaceFormulas, replaceVisual, replaceStyle,
                allowUnknownType: unchangedImportedUnknownType, updatingExisting: true);
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            WriteLock(() => {
                OfficeXmlNode backing = RequireAttachedConditionalFormattingRule(rule);
                bool extended = backing.Is(Spreadsheet2010Namespace, "cfRule");
                OfficeXmlNode owner = rule.OwnerContainer;
                if (ConditionalOwnerRange(owner, extended) != range && ReadConditionalRuleChildren(owner, extended).Skip(1).Any()) {
                    OfficeXmlNode split = CloneConditionalOwner(owner, backing, range, extended, splitExisting: true);
                    backing.RemoveKeepingLeadingMarkup();
                    owner = split;
                    backing = ReadConditionalRuleChildren(owner, extended).First();
                    rule.OwnerContainer = owner;
                    rule.BackingRule = backing;
                }
                SetConditionalOwnerRange(owner, range, extended);
                ApplyConditionalFormattingRule(backing, rule, extended, creating: false, replaceFormulas, replaceVisual, replaceStyle);
                _nextConditionalFormattingPriority = 0;
                CaptureConditionalFormattingProjectionSignatures(rule);
            });
        }

        /// <summary>Clones a rule and its unrecognized attributes and children to another range.</summary>
        public ExcelConditionalFormattingInfo CloneConditionalFormattingRule(
            ExcelConditionalFormattingInfo rule, string targetRange, int? priority = null) {
            ArgumentNullException.ThrowIfNull(rule);
            string range = ValidateConditionalFormattingRange(targetRange);
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            ExcelConditionalFormattingInfo? result = null;
            WriteLock(() => {
                OfficeXmlNode backing = RequireAttachedConditionalFormattingRule(rule);
                bool extended = backing.Is(Spreadsheet2010Namespace, "cfRule");
                int assignedPriority = priority ?? GetNextConditionalFormattingPriority();
                ArgumentOutOfRangeException.ThrowIfNegativeOrZero(assignedPriority, nameof(priority));
                OfficeXmlNode container = CloneConditionalOwner(rule.OwnerContainer, backing, range, extended);
                OfficeXmlNode clone = ReadConditionalRuleChildren(container, extended).First();
                SetConditionalFormattingPriority(clone, assignedPriority);
                if (extended) clone.SetAttribute("id", BracedGuid());
                result = ReadConditionalRuleMarkup(clone, range);
            });
            return result!;
        }

        /// <summary>Removes one attached conditional-formatting rule.</summary>
        public void RemoveConditionalFormattingRule(ExcelConditionalFormattingInfo rule) {
            ArgumentNullException.ThrowIfNull(rule);
            WriteLock(() => {
                OfficeXmlNode backing = RequireAttachedConditionalFormattingRule(rule);
                OfficeXmlNode container = rule.OwnerContainer;
                bool extended = backing.Is(Spreadsheet2010Namespace, "cfRule");
                backing.RemoveKeepingLeadingMarkup();
                if (!ReadConditionalRuleChildren(container, extended).Any()
                    && container.Children().ToList().All(child => extended && child.Is(ExcelFormulaNamespace, "sqref"))) {
                    container.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                }
                CleanupEmptyConditionalFormattingOwners();
                rule.BackingRule = default;
                rule.OwnerContainer = default;
                _nextConditionalFormattingPriority = 0;
            });
        }

        /// <summary>Reassigns consecutive priorities to the supplied list of every attached rule.</summary>
        public void ReorderConditionalFormattingRules(IReadOnlyList<ExcelConditionalFormattingInfo> orderedRules) {
            ArgumentNullException.ThrowIfNull(orderedRules);
            WriteLock(() => {
                var current = new HashSet<OfficeXmlNode>(EnumerateAttachedConditionalFormattingRules());
                if (current.Count != orderedRules.Count) {
                    throw new ArgumentException("The ordered rule list must contain every worksheet conditional-formatting rule exactly once.", nameof(orderedRules));
                }
                var orderedBacking = new List<OfficeXmlNode>(orderedRules.Count);
                foreach (ExcelConditionalFormattingInfo rule in orderedRules) {
                    OfficeXmlNode backing = RequireAttachedConditionalFormattingRule(rule);
                    if (!current.Remove(backing)) {
                        throw new ArgumentException("The ordered rule list contains a duplicate or detached rule.", nameof(orderedRules));
                    }
                    orderedBacking.Add(backing);
                }
                for (int index = 0; index < orderedBacking.Count; index++) {
                    SetConditionalFormattingPriority(orderedBacking[index], index + 1);
                    orderedRules[index].Priority = index + 1;
                }
                _nextConditionalFormattingPriority = orderedRules.Count + 1;
            });
        }

        private void ApplyConditionalFormattingRule(OfficeXmlNode rule, ExcelConditionalFormattingInfo definition, bool extended,
            bool creating, bool replaceFormulas, bool replaceVisual, bool replaceStyle) {
            SetRuleAttribute(rule, "type", ToConditionalFormattingToken(definition.Type));
            SetRuleAttribute(rule, "operator", ToConditionalFormattingToken(definition.Operator));
            SetRuleAttribute(rule, "text", definition.Text);
            SetRuleAttribute(rule, "timePeriod", ToConditionalFormattingToken(definition.TimePeriod));
            rule.SetInt32Attribute("priority", definition.Priority > 0 ? definition.Priority : creating ? GetNextConditionalFormattingPriority() : 1);
            rule.SetBooleanAttribute("stopIfTrue", definition.StopIfTrue);
            if (!extended) {
                uint? differential = replaceStyle ? CreateOrReuseStandardConditionalDifferentialFormat(definition) : definition.DifferentialFormatId;
                rule.SetUInt32Attribute("dxfId", differential);
                definition.DifferentialFormatId = differential;
            }
            rule.SetUInt32Attribute("rank", definition.TopBottomRank);
            rule.SetAttribute("bottom", definition.TopBottomBottom ? "1" : null);
            rule.SetAttribute("percent", definition.TopBottomPercent ? "1" : null);
            rule.SetAttribute("aboveAverage", definition.AboveAverageAbove ? null : "0");
            rule.SetAttribute("equalAverage", definition.AboveAverageEqual ? "1" : null);
            rule.SetInt32Attribute("stdDev", definition.AboveAverageStdDev);
            if (replaceFormulas) ReplaceRuleFormulas(rule, definition.Formulas, extended);
            if (replaceVisual) SynchronizeRuleVisual(rule, definition, extended);
            if (extended && replaceStyle) ApplyOffice2010ConditionalDifferentialFormat(rule, definition);
        }

        private static void ReplaceRuleFormulas(OfficeXmlNode rule, IReadOnlyList<string> formulas, bool extended) {
            string name = extended ? "f" : "formula";
            foreach (OfficeXmlNode child in rule.Children().ToList()) {
                if (extended ? child.Is(ExcelFormulaNamespace, name) : child.Is(WorksheetMarkup, name)) child.RemoveKeepingLeadingMarkup();
            }
            OfficeXmlNode before = rule.FirstChild;
            foreach (string formula in formulas ?? Array.Empty<string>()) {
                if (string.IsNullOrWhiteSpace(formula)) {
                    throw new ArgumentException("Conditional-formatting formulas cannot be empty.", nameof(formulas));
                }
                OfficeXmlNode created = extended ? rule.CreateElement(ExcelFormulaNamespace, name, "xm") : rule.CreateElement(WorksheetMarkup, name);
                rule.InsertBefore(created, before).SetInnerText(formula);
            }
        }

        private static void SynchronizeRuleVisual(OfficeXmlNode rule, ExcelConditionalFormattingInfo definition, bool extended) {
            string? kind = ToConditionalFormattingToken(definition.Type);
            OfficeXmlNode visual = ConditionalChild(rule, kind ?? string.Empty, extended);
            foreach (OfficeXmlNode other in rule.Children().ToList()) {
                if (other != visual && other.NamespaceUri == rule.NamespaceUri && other.LocalName is ("colorScale" or "dataBar" or "iconSet"))
                    other.RemoveKeepingLeadingMarkup();
            }
            if (kind is not ("colorScale" or "dataBar" or "iconSet")) return;
            if (visual.IsNone) visual = rule.InsertBefore(CreateConditionalElement(rule, kind, extended), FindRuleExtension(rule));
            if (kind == "colorScale") {
                SynchronizeConditionalThresholds(visual, definition.ColorScaleThresholds, null, extended);
                SynchronizeConditionalColors(visual, definition.ColorScaleColors, extended);
            } else if (kind == "dataBar") {
                visual.SetBooleanAttribute("showValue", definition.DataBarShowValue);
                if (extended) {
                    visual.SetUInt32Attribute("minLength", definition.DataBarMinimumLength);
                    visual.SetUInt32Attribute("maxLength", definition.DataBarMaximumLength);
                    visual.SetBooleanAttribute("border", definition.DataBarBorder);
                    visual.SetBooleanAttribute("gradient", definition.DataBarGradient);
                    SetRuleAttribute(visual, "direction", ToConditionalFormattingToken(definition.DataBarDirection));
                    SetRuleAttribute(visual, "axisPosition", ToConditionalFormattingToken(definition.DataBarAxisPosition));
                    visual.SetBooleanAttribute("negativeBarColorSameAsPositive", definition.DataBarNegativeColorSameAsPositive);
                    visual.SetBooleanAttribute("negativeBarBorderColorSameAsPositive", definition.DataBarNegativeBorderColorSameAsPositive);
                }
                SynchronizeConditionalThresholds(visual, definition.DataBarThresholds, null, extended);
                if (extended) {
                    foreach (var color in new[] { ("fillColor", definition.DataBarColor), ("borderColor", definition.DataBarBorderColor),
                        ("negativeFillColor", definition.DataBarNegativeColor), ("negativeBorderColor", definition.DataBarNegativeBorderColor),
                        ("axisColor", definition.DataBarAxisColor) }) SetOffice2010DataBarColor(visual, color.Item1, color.Item2);
                } else if (!string.IsNullOrWhiteSpace(definition.DataBarColor)) {
                    OfficeXmlNode color = ConditionalChild(visual, "color", extended);
                    if (color.IsNone) color = visual.Append(CreateConditionalElement(visual, "color", extended));
                    SetConditionalFormattingColor(color, definition.DataBarColor!);
                }
            } else {
                visual.SetBooleanAttribute("showValue", definition.IconSetShowValue);
                visual.SetBooleanAttribute("reverse", definition.IconSetReverse);
                if (extended) {
                    visual.SetBooleanAttribute("percent", definition.IconSetPercent);
                    visual.SetBooleanAttribute("custom", definition.IconSetCustom);
                }
                SetRuleAttribute(visual, "iconSet", ToConditionalIconSetToken(definition.IconSet));
                SynchronizeConditionalThresholds(visual, null, definition.IconSetThresholds, extended);
                if (extended) SynchronizeOffice2010CustomIcons(visual, definition.CustomIcons);
            }
        }

        private static OfficeXmlNode CreateConditionalElement(OfficeXmlNode parent, string name, bool extended) =>
            extended ? parent.CreateElement(Spreadsheet2010Namespace, name, "x14") : parent.CreateElement(WorksheetMarkup, name);

        private static OfficeXmlNode ConditionalChild(OfficeXmlNode parent, string name, bool extended) =>
            extended ? parent.Child(Spreadsheet2010Namespace, name) : parent.Child(WorksheetMarkup, name);

        private static IEnumerable<OfficeXmlNode> ConditionalChildren(OfficeXmlNode parent, string name, bool extended) {
            foreach (OfficeXmlNode child in parent.Children()) {
                if (extended ? child.Is(Spreadsheet2010Namespace, name) : child.Is(WorksheetMarkup, name)) yield return child;
            }
        }

        private static void SynchronizeConditionalThresholds(OfficeXmlNode visual, IReadOnlyList<ExcelConditionalFormatThreshold>? thresholds,
            IReadOnlyList<ExcelConditionalIconSetThreshold>? icons, bool extended) {
            int count = thresholds?.Count ?? icons?.Count ?? 0;
            List<OfficeXmlNode> elements = ConditionalChildren(visual, "cfvo", extended).ToList();
            if (elements.Count != count) {
                foreach (OfficeXmlNode element in elements) element.RemoveKeepingLeadingMarkup();
                elements.Clear();
                OfficeXmlNode before = visual.FirstChild;
                for (int index = 0; index < count; index++) {
                    elements.Add(visual.InsertBefore(CreateConditionalElement(visual, "cfvo", extended), before));
                }
            }
            for (int index = 0; index < count; index++) {
                OfficeXmlNode element = elements[index];
                string? type = thresholds != null ? thresholds[index].Type : icons![index].Type;
                string? text = thresholds != null ? thresholds[index].Value : icons![index].Value;
                if (!extended) SetRuleAttribute(element, "val", text);
                element.SetBooleanAttribute("gte", icons?[index].GreaterThanOrEqual);
                SetRuleAttribute(element, "type", ToConditionalFormatValueToken(type));
                if (extended) {
                    OfficeXmlNode formula = element.Child(ExcelFormulaNamespace, "f");
                    if (string.IsNullOrWhiteSpace(text)) formula.RemoveKeepingLeadingMarkup();
                    else {
                        if (formula.IsNone) formula = element.InsertBefore(element.CreateElement(ExcelFormulaNamespace, "f", "xm"), element.FirstChild);
                        formula.SetInnerText(text!);
                    }
                }
            }
        }

        private static void SynchronizeConditionalColors(OfficeXmlNode scale, IReadOnlyList<string> colors, bool extended) {
            if (colors.Count == 0) return;
            List<OfficeXmlNode> existing = ConditionalChildren(scale, "color", extended).ToList();
            if (existing.Count != colors.Count) {
                if (colors.Any(string.IsNullOrWhiteSpace)) {
                    throw new ArgumentException("Imported theme, indexed, or automatic color slots can only be preserved in their original positions.", nameof(colors));
                }
                foreach (OfficeXmlNode color in existing) color.RemoveKeepingLeadingMarkup();
                existing.Clear();
                foreach (string _ in colors) existing.Add(scale.Append(CreateConditionalElement(scale, "color", extended)));
            }
            for (int index = 0; index < colors.Count; index++) {
                if (!string.IsNullOrWhiteSpace(colors[index])) SetConditionalFormattingColor(existing[index], colors[index]);
            }
        }

        private static void SetConditionalFormattingColor(OfficeXmlNode color, string value) {
            string normalized = NormalizeHexColor(value);
            if (string.Equals(color.Attribute("rgb"), normalized, StringComparison.OrdinalIgnoreCase)) return;
            foreach (string attr in new[] { "auto", "indexed", "theme", "tint" }) color.SetAttribute(attr, null);
            color.SetAttribute("rgb", normalized);
        }

        private static readonly string[] Office2010DataBarColors = { "fillColor", "borderColor", "negativeFillColor", "negativeBorderColor", "axisColor" };

        private static void SetOffice2010DataBarColor(OfficeXmlNode bar, string name, string? value) {
            if (string.IsNullOrWhiteSpace(value)) return;
            OfficeXmlNode color = bar.Child(Spreadsheet2010Namespace, name);
            if (color.IsNone) {
                int rank = Array.IndexOf(Office2010DataBarColors, name);
                OfficeXmlNode before = bar.Children().ToList().FirstOrDefault(child => child.NamespaceUri == Spreadsheet2010Namespace
                    && (child.LocalName == "extLst" || Array.IndexOf(Office2010DataBarColors, child.LocalName) > rank));
                color = bar.InsertBefore(CreateConditionalElement(bar, name, extended: true), before);
            }
            SetConditionalFormattingColor(color, value!);
        }

        private static void SynchronizeOffice2010CustomIcons(OfficeXmlNode iconSet, IReadOnlyList<ExcelConditionalFormatIcon> icons) {
            List<OfficeXmlNode> existing = ConditionalChildren(iconSet, "cfIcon", extended: true).ToList();
            if (existing.Count != icons.Count) {
                foreach (OfficeXmlNode icon in existing) icon.RemoveKeepingLeadingMarkup();
                existing.Clear();
                foreach (ExcelConditionalFormatIcon _ in icons) existing.Add(iconSet.Append(CreateConditionalElement(iconSet, "cfIcon", extended: true)));
            }
            for (int index = 0; index < icons.Count; index++) {
                existing[index].SetUInt32Attribute("iconId", icons[index].IconId);
                SetRuleAttribute(existing[index], "iconSet", ToConditionalIconSetToken(icons[index].IconSet));
            }
        }

        private static OfficeXmlNode FindRuleExtension(OfficeXmlNode rule) =>
            rule.Children().ToList().FirstOrDefault(element => element.Is(WorksheetMarkup, "extLst")
                || element.Is(Spreadsheet2010Namespace, "extLst"));

        private OfficeXmlNode GetOrCreateOffice2010ConditionalFormattings() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode extensions = worksheet.Child(WorksheetMarkup, "extLst");
            if (extensions.IsNone) extensions = AppendConditionalMarkup(worksheet, "extLst");
            OfficeXmlNode extension = extensions.Children(WorksheetMarkup, "ext").ToList().FirstOrDefault(candidate =>
                string.Equals(candidate.Attribute("uri"), Office2010ConditionalFormattingExtensionUri, StringComparison.OrdinalIgnoreCase));
            if (extension.IsNone) {
                extension = AppendConditionalMarkup(extensions, "ext");
                extension.SetAttribute("uri", Office2010ConditionalFormattingExtensionUri);
            }
            OfficeXmlNode group = extension.Child(Spreadsheet2010Namespace, "conditionalFormattings");
            return group.Exists ? group : extension.Append(CreateConditionalElement(extension, "conditionalFormattings", extended: true));
        }

        private OfficeXmlNode RequireAttachedConditionalFormattingRule(ExcelConditionalFormattingInfo rule) {
            OfficeXmlNode backing = rule.BackingRule;
            OfficeXmlNode owner = rule.OwnerContainer;
            ExcelSheet? sourceSheet = rule.OwnerSheet;
            if (sourceSheet == null || !ReferenceEquals(sourceSheet.Document, Document) || sourceSheet.SheetEntryMarkup != SheetEntryMarkup
                || backing.IsNone || owner.IsNone || FindConditionalRuleOwner(backing) != owner || !owner.IsInside(WorksheetMetadataRoot)) {
                throw new InvalidOperationException("The conditional-formatting rule is detached or belongs to another worksheet.");
            }
            return backing;
        }

        private static OfficeXmlNode FindConditionalRuleOwner(OfficeXmlNode rule) {
            OfficeXmlNode owner = rule.Parent;
            if (rule.Is(Spreadsheet2010Namespace, "cfRule")) {
                return owner.Is(Spreadsheet2010Namespace, "conditionalFormatting") ? owner : default;
            }

            for (int depth = 0; owner.Exists && depth <= 32; depth++) {
                if (owner.Is(WorksheetMarkup, "conditionalFormatting")) return owner;
                OfficeXmlNode compatibility = owner.Parent;
                if (!compatibility.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")
                    || GetWorksheetCompatibilityBranch(compatibility) != owner) break;
                owner = compatibility.Parent;
            }
            return default;
        }

        private IEnumerable<OfficeXmlNode> EnumerateAttachedConditionalFormattingRules() {
            foreach ((OfficeXmlNode container, bool extended) in ReadConditionalFormattingOwners()) {
                foreach (OfficeXmlNode rule in ReadConditionalRuleChildren(container, extended)) yield return rule;
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadConditionalRuleChildren(OfficeXmlNode owner, bool extended) =>
            extended ? ConditionalChildren(owner, "cfRule", extended: true) : SelectedWorksheetMetadataChildren(owner, "cfRule");

        private static string ConditionalOwnerRange(OfficeXmlNode owner, bool extended) =>
            extended ? owner.Child(ExcelFormulaNamespace, "sqref").InnerText : owner.Attribute("sqref") ?? string.Empty;

        private static void SetConditionalOwnerRange(OfficeXmlNode owner, string range, bool extended) {
            if (!extended) {
                owner.SetAttribute("sqref", range);
                return;
            }
            OfficeXmlNode target = owner.Child(ExcelFormulaNamespace, "sqref");
            if (target.IsNone) target = owner.Append(owner.CreateElement(ExcelFormulaNamespace, "sqref", "xm"));
            target.SetInnerText(range);
        }

        private OfficeXmlNode CloneConditionalOwner(OfficeXmlNode owner, OfficeXmlNode rule, string range, bool extended, bool splitExisting = false) {
            int ruleIndex = ReadConditionalRuleChildren(owner, extended).TakeWhile(candidate => candidate != rule).Count();
            OfficeXmlNode clone = owner.Clone(preserveMarkup: true);
            // Resolve Requires after attachment, using the same namespace bindings as the original.
            if (splitExisting || (!extended && owner.Parent != WorksheetMetadataRoot)) clone = owner.InsertAfterSelf(clone);
            else if (extended) clone = owner.Parent.Append(clone);
            else clone = InsertConditionalFormattingMarkup(WorksheetMetadataRoot, clone);
            List<OfficeXmlNode> rules = ReadConditionalRuleChildren(clone, extended).ToList();
            OfficeXmlNode keep = rules[ruleIndex];
            foreach (OfficeXmlNode candidate in rules) {
                if (candidate != keep) candidate.RemoveKeepingLeadingMarkup();
            }
            SetConditionalOwnerRange(clone, range, extended);
            return clone;
        }

        private void CleanupEmptyConditionalFormattingOwners() {
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(Office2010ConditionalFormattingExtensionUri, "conditionalFormattings").ToList()) {
                if (group.FirstChild.IsNone) group.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            }
            CleanupEmptyMetadataExtensions();
        }

        private static void SetConditionalFormattingPriority(OfficeXmlNode rule, int priority) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(priority);
            rule.SetInt32Attribute("priority", priority);
        }

        private static string ValidateConditionalFormattingRange(string range) {
            ArgumentException.ThrowIfNullOrWhiteSpace(range);
            var normalized = new List<string>();
            foreach (ReferenceListPart part in SplitReferenceList(range.Trim())) {
                if (!TryParseReference(part, out _)) {
                    throw new ArgumentException($"Invalid conditional-formatting A1 reference '{part}'.", nameof(range));
                }
                normalized.Add(part.ToString());
            }
            if (normalized.Count == 0) throw new ArgumentException("A conditional-formatting range is required.", nameof(range));
            return string.Join(" ", normalized);
        }

        private static void SetRuleAttribute(OfficeXmlNode element, string name, string? value) =>
            element.SetAttribute(name, string.IsNullOrWhiteSpace(value) ? null : value);

        private static string? ToConditionalFormattingToken(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            return char.ToLowerInvariant(value![0]) + value.Substring(1);
        }

        private static string? ToConditionalFormatValueToken(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            if (string.Equals(value, "Minimum", StringComparison.OrdinalIgnoreCase)) return "min";
            if (string.Equals(value, "Maximum", StringComparison.OrdinalIgnoreCase)) return "max";
            if (string.Equals(value, "Number", StringComparison.OrdinalIgnoreCase)) return "num";
            return ToConditionalFormattingToken(value);
        }

        private static string? ToConditionalIconSetToken(string? value) {
            string? normalized = NormalizeConditionalIconSetName(value);
            if (string.IsNullOrWhiteSpace(normalized)) return null;
            if (normalized!.StartsWith("Three", StringComparison.Ordinal)) return "3" + normalized.Substring(5);
            if (normalized.StartsWith("Four", StringComparison.Ordinal)) return "4" + normalized.Substring(4);
            if (normalized.StartsWith("Five", StringComparison.Ordinal)) return "5" + normalized.Substring(4);
            return ToConditionalFormattingToken(normalized);
        }

    }
}
