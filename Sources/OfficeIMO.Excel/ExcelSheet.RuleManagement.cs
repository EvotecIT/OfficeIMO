using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        internal bool HasConditionalFormatting => ReadConditionalFormattingOwners().Any();

        internal int CountConditionalFormattingRules() => Locking.ExecuteRead(
            _excelDocument.EnsureLock(), () => {
                int count = 0;
                foreach (OfficeXmlNode _ in EnumerateAttachedConditionalFormattingRules()) {
                    if (count < int.MaxValue) count++;
                }
                return count;
            });

        private IEnumerable<(OfficeXmlNode Owner, bool Extended)> ReadConditionalFormattingOwners() {
            foreach (OfficeXmlNode owner in SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "conditionalFormatting"))
                yield return (owner, false);
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(Office2010ConditionalFormattingExtensionUri, "conditionalFormattings")) {
                foreach (OfficeXmlNode owner in ConditionalChildren(group, "conditionalFormatting", extended: true))
                    yield return (owner, true);
            }
        }

        /// <summary>
        /// Lists conditional formatting rules on the worksheet.
        /// </summary>
        public IReadOnlyList<ExcelConditionalFormat> GetConditionalFormattingRules(string? a1Range = null) =>
            GetConditionalFormattingRules(a1Range, int.MaxValue, out _);

        internal IReadOnlyList<ExcelConditionalFormat> GetConditionalFormattingRules(
            string? a1Range,
            int maximumRules,
            out bool truncated) {
            var result = Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                IReadOnlyList<ExcelConditionalFormat> rules = GetConditionalFormattingRulesCore(
                    a1Range,
                    maximumRules,
                    out bool wasTruncated);
                return (Rules: rules, Truncated: wasTruncated);
            });
            truncated = result.Truncated;
            return result.Rules;
        }

        private IReadOnlyList<ExcelConditionalFormat> GetConditionalFormattingRulesCore(
            string? a1Range,
            int maximumRules,
            out bool truncated) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumRules);

            truncated = false;
            (int r1, int c1, int r2, int c2)? filter = string.IsNullOrWhiteSpace(a1Range) ? null : ParseReferenceArgument(a1Range!);
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(workbook);
            var list = new List<ExcelConditionalFormat>();
            SortedSet<ConditionalFormattingCandidate>? retained = maximumRules == int.MaxValue
                ? null
                : new SortedSet<ConditionalFormattingCandidate>(ConditionalFormattingCandidateComparer.Instance);
            long ruleOrder = 0L;
            bool discoveryLimitReached = false;
            int maximumDiscoveryItems = maximumRules == int.MaxValue
                ? int.MaxValue
                : maximumRules + 1;
            int containersExamined = 0;
            // A finite maximum is also a hard discovery-work budget. One lookahead rule may
            // replace the current worst candidate; truncated signals that later priorities
            // were intentionally not inspected.
            foreach ((OfficeXmlNode conditional, bool extended) in ReadConditionalFormattingOwners()) {
                if (retained != null && containersExamined++ >= maximumDiscoveryItems) {
                    truncated = true;
                    break;
                }
                string range = ConditionalOwnerRange(conditional, extended);
                if (filter.HasValue && !string.IsNullOrWhiteSpace(range)) {
                    long maximumRangeCharacters = (long)maximumDiscoveryItems * 64L;
                    if (range.Length > maximumRangeCharacters) {
                        truncated = true;
                        break;
                    }
                    bool referencesTruncated;
                    if (!ReferenceListOverlaps(
                        range,
                        filter.Value,
                        maximumDiscoveryItems,
                        out referencesTruncated)) {
                        if (referencesTruncated) {
                            truncated = true;
                            break;
                        }
                        continue;
                    }
                }

                foreach (OfficeXmlNode rule in ReadConditionalRuleChildren(conditional, extended)) {
                    if (retained == null) {
                        list.Add(ReadConditionalFormattingInfo(rule, range, stylesheet, workbook));
                        continue;
                    }

                    var candidate = new ConditionalFormattingCandidate(
                        rule,
                        range,
                        NormalizeConditionalFormattingPriority(rule),
                        ruleOrder++);
                    if (retained.Count < maximumRules) {
                        retained.Add(candidate);
                        continue;
                    }

                    truncated = true;
                    ConditionalFormattingCandidate worst = retained.Max;
                    if (ConditionalFormattingCandidateComparer.Instance.Compare(candidate, worst) < 0) {
                        retained.Remove(worst);
                        retained.Add(candidate);
                    }
                    discoveryLimitReached = true;
                    break;
                }

                if (discoveryLimitReached) break;
            }

            if (retained != null) {
                foreach (ConditionalFormattingCandidate candidate in retained) {
                    list.Add(ReadConditionalFormattingInfo(candidate.Rule, candidate.Range, stylesheet, workbook));
                }
            }

            return list;
        }

        private ExcelConditionalFormat ReadConditionalRuleMarkup(OfficeXmlNode rule, string range) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            if (rule.Is(WorksheetMarkup, "cfRule") && rule.UInt32Attribute("dxfId") is uint id) {
                OfficeXmlNode format = _excelDocument.ReadConditionalDifferentialFormat(id, out OfficeXmlNode styles);
                return ReadConditionalFormattingInfo(rule, range, styles, workbook, format);
            }
            return ReadConditionalFormattingInfo(rule, range, default, workbook);
        }

        private ExcelConditionalFormat ReadConditionalFormattingInfo(OfficeXmlNode rule, string range,
            OfficeXmlNode stylesheet, ExcelPartRef workbook, OfficeXmlNode? indexedFormat = null) {
            if (rule.Is(Spreadsheet2010Namespace, "cfRule")) {
                return ReadOffice2010ConditionalFormattingInfo(rule, range, worksheetStyles: stylesheet, workbook);
            }
            uint? differentialFormatId = rule.UInt32Attribute("dxfId");
            OfficeXmlNode differential = indexedFormat ?? (differentialFormatId.HasValue
                ? ExcelStylesheet.StyleEntry(stylesheet, "dxfs", "dxf", differentialFormatId.Value)
                : default);
            OfficeXmlNode font = ExcelStylesheet.StyleCollection(differential, "font");
            OfficeXmlNode fill = ExcelStylesheet.StyleCollection(differential, "fill");
            OfficeXmlNode border = ExcelStylesheet.StyleCollection(differential, "border");
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(stylesheet, "colors"), "indexedColors");
            OfficeXmlNode? scheme = null;
            OfficeXmlNode ColorScheme() => scheme ??= ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root);
            string? ResolveColor(OfficeXmlNode color) => ExcelThemeColorResolver.Resolve(color, ColorScheme, palette);
            OfficeXmlNode pattern = ExcelStylesheet.StyleCollection(fill, "patternFill");
            OfficeXmlNode foreground = ExcelStylesheet.StyleCollection(pattern, "fgColor");
            OfficeXmlNode background = ExcelStylesheet.StyleCollection(pattern, "bgColor");
            // A conditional fill without a pattern is solid, and a solid one shows its background color.
            bool solid = pattern.Exists && (pattern.Attribute("patternType") ?? "solid") == "solid";
            string? fontName = ExcelStylesheet.StyleCollection(font, "name").Attribute("val");
            double? fontSize = ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val");
            OfficeXmlNode owner = FindConditionalRuleOwner(rule);
            var info = new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Standard,
                OwnerSheet = this,
                OwnerContainer = owner,
                BackingRule = rule,
                HasPreservedUnknownMarkup = HasUnprojectedConditionalFormattingMarkup(rule, owner),
                Range = range,
                Text = rule.Attribute("text"),
                Priority = rule.Int32Attribute("priority") ?? 0,
                StopIfTrue = rule.BooleanAttribute("stopIfTrue") ?? false,
                DifferentialFormatId = differentialFormatId,
                IsDirectRgbSolidFillOnlyDifferentialStyle = solid && IsDirectRgbSolidFillOnlyDifferentialStyle(differential, fill, pattern, foreground),
                DifferentialFillColor = solid ? ExcelColor.TryFromArgb(ResolveColor(background) ?? ResolveColor(foreground)) : null,
                DifferentialFontColor = ExcelColor.TryFromArgb(ResolveColor(ExcelStylesheet.StyleCollection(font, "color"))),
                DifferentialFontBold = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "b")),
                DifferentialFontItalic = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "i")),
                DifferentialFontStrikethrough = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "strike")),
                DifferentialFontUnderlineStyle = ReadDifferentialUnderline(ExcelStylesheet.StyleCollection(font, "u")),
                DifferentialFontName = string.IsNullOrWhiteSpace(fontName) ? null : fontName,
                DifferentialFontSize = fontSize is > 0D ? OfficeLength.Points(fontSize.Value) : null,
                DifferentialNumberFormat = ReadDifferentialNumberFormat(ExcelStylesheet.StyleCollection(differential, "numFmt")),
                DifferentialBorder = RemoveDifferentialColorOnlyBorderSides(BuildBorderSnapshot(border, ResolveColor)),
                Formulas = rule.Children(WorksheetMarkup, "formula").ToList().Select(formula => formula.InnerText).ToArray(),
                ColorScaleColors = ConditionalChildren(rule.Child(WorksheetMarkup, "colorScale"), "color", extended: false)
                    .Select(color => ExcelColor.TryFromArgb(color.Attribute("rgb"))).ToArray(),
                ColorScaleThresholds = ReadConditionalThresholds(rule.Child(WorksheetMarkup, "colorScale"), extended: false),
                DataBarColor = ConditionalChildren(rule.Child(WorksheetMarkup, "dataBar"), "color", extended: false)
                    .Select(color => ExcelColor.TryFromArgb(color.Attribute("rgb"))).FirstOrDefault(color => color.HasValue),
                DataBarThresholds = ReadConditionalThresholds(rule.Child(WorksheetMarkup, "dataBar"), extended: false),
                DataBarMinimumLength = rule.Child(WorksheetMarkup, "dataBar").UInt32Attribute("minLength"),
                DataBarMaximumLength = rule.Child(WorksheetMarkup, "dataBar").UInt32Attribute("maxLength"),
                DataBarShowValue = rule.Child(WorksheetMarkup, "dataBar").BooleanAttribute("showValue") ?? true,
                IconSetShowValue = rule.Child(WorksheetMarkup, "iconSet").BooleanAttribute("showValue") ?? true,
                IconSetReverse = rule.Child(WorksheetMarkup, "iconSet").BooleanAttribute("reverse") ?? false,
                IconSetThresholds = ReadConditionalIconThresholds(rule.Child(WorksheetMarkup, "iconSet"), extended: false),
                TopBottomRank = rule.UInt32Attribute("rank"),
                TopBottomBottom = rule.BooleanAttribute("bottom") ?? false,
                TopBottomPercent = rule.BooleanAttribute("percent") ?? false,
                AboveAverageAbove = rule.BooleanAttribute("aboveAverage") ?? true,
                AboveAverageEqual = rule.BooleanAttribute("equalAverage") ?? false,
                AboveAverageStdDev = rule.Int32Attribute("stdDev")
            };
            ReadConditionalFormattingTokens(info, rule, rule.Child(WorksheetMarkup, "iconSet"));
            CaptureConditionalFormattingProjectionSignatures(info);
            return info;
        }

        private static (uint Id, string Code)? ReadDifferentialNumberFormat(OfficeXmlNode format) {
            if (format.IsNone) return null;
            uint id = format.UInt32Attribute("numFmtId") ?? 0U;
            string? code = format.Attribute("formatCode") ?? ExcelBuiltInNumberFormats.GetCode(id);
            return string.IsNullOrEmpty(code) ? null : (id, code!);
        }

        /// <summary>The place of a rule in the order. Rules without a usable priority come after every stored one.</summary>
        private static long NormalizeConditionalFormattingPriority(OfficeXmlNode rule) {
            int priority = rule.Int32Attribute("priority") ?? 0;
            return priority <= 0 ? long.MaxValue : priority;
        }

        /// <summary>
        /// Gives rules with a missing, invalid or repeated priority one of their own, without changing the order in which the
        /// worksheet's ordinary and Office 2010 rules apply. Rules without a usable priority come last. When no higher priority is
        /// left for them, all rules are numbered again in that order. The result says whether a rule changed.
        /// </summary>
        private bool RepairConditionalFormattingPriorities(bool renumber = false) {
            // An Office 2010 data bar without a priority only adds settings to the ordinary rule that names its id.
            OfficeXmlNode[] rules = EnumerateAttachedConditionalFormattingRules()
                .Where(static rule => rule.HasAttribute("priority") || !rule.Is(Spreadsheet2010Namespace, "cfRule") || rule.Attribute("type") != "dataBar")
                .OrderBy(NormalizeConditionalFormattingPriority)
                .ToArray();
            var priorities = new int[rules.Length];
            int last = 0;
            for (int index = 0; index < rules.Length; index++) {
                int priority = rules[index].Int32Attribute("priority") ?? 0;
                if (priority <= last) {
                    renumber |= last == int.MaxValue;
                    priority = renumber ? last : last + 1;
                }
                priorities[index] = last = priority;
            }
            bool changed = false;
            for (int index = 0; index < rules.Length; index++) {
                int priority = renumber ? index + 1 : priorities[index];
                if (rules[index].Int32Attribute("priority") == priority) continue;
                rules[index].SetInt32Attribute("priority", priority);
                changed = true;
            }
            Persistence.LastConditionalFormattingPriority = 0;
            return changed;
        }

        private readonly struct ConditionalFormattingCandidate {
            internal ConditionalFormattingCandidate(
                OfficeXmlNode rule,
                string range,
                long priority,
                long order) {
                Rule = rule;
                Range = range;
                Priority = priority;
                Order = order;
            }

            internal OfficeXmlNode Rule { get; }
            internal string Range { get; }
            internal long Priority { get; }
            internal long Order { get; }
        }

        private sealed class ConditionalFormattingCandidateComparer : IComparer<ConditionalFormattingCandidate> {
            internal static readonly ConditionalFormattingCandidateComparer Instance = new ConditionalFormattingCandidateComparer();

            public int Compare(ConditionalFormattingCandidate left, ConditionalFormattingCandidate right) {
                int priority = left.Priority.CompareTo(right.Priority);
                return priority != 0 ? priority : left.Order.CompareTo(right.Order);
            }
        }

        /// <summary>
        /// Clears conditional formatting rules, optionally restricted to a range.
        /// </summary>
        public void ClearConditionalFormatting(string? a1Range = null) {
            WriteLock(() => ClearConditionalFormattingCore(a1Range));
        }

        internal ExcelConditionalFormat CreateConditionalFormulaRule(string range, string formula, OfficeColor? fillColor, bool stopIfTrue, int? priority) {
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.Expression, null, new[] { formula }, stopIfTrue, fillColor, priority);
        }

        internal ExcelConditionalFormat CreateConditionalDuplicateValuesRule(string range, OfficeColor? fillColor) {
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.DuplicateValues, null, Array.Empty<string>(), stopIfTrue: false, fillColor: fillColor, priority: null);
        }

        internal ExcelConditionalFormat CreateConditionalUniqueValuesRule(string range, OfficeColor? fillColor) {
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.UniqueValues, null, Array.Empty<string>(), stopIfTrue: false, fillColor: fillColor, priority: null);
        }

        internal ExcelConditionalFormat CreateConditionalAboveAverageRule(
            string range,
            bool aboveAverage,
            bool equalAverage,
            uint? standardDeviation,
            OfficeColor? fillColor,
            bool stopIfTrue) {
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.AboveAverage, rule => {
                rule.SetBooleanAttribute("aboveAverage", aboveAverage);
                rule.SetBooleanAttribute("equalAverage", equalAverage);
                if (standardDeviation.HasValue) {
                    rule.SetInt32Attribute("stdDev", checked((int)standardDeviation.Value));
                }
            }, Array.Empty<string>(), stopIfTrue, fillColor: fillColor);
        }

        internal ExcelConditionalFormat CreateConditionalTopBottomRule(string range, uint rank, bool bottom, bool percent, OfficeColor? fillColor) {
            if (rank == 0) throw new ArgumentOutOfRangeException(nameof(rank));
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.Top10, rule => {
                rule.SetUInt32Attribute("rank", rank);
                rule.SetBooleanAttribute("bottom", bottom);
                rule.SetBooleanAttribute("percent", percent);
            }, Array.Empty<string>(), stopIfTrue: false, fillColor: fillColor);
        }

        internal ExcelConditionalFormat CreateConditionalTextRule(string range, ExcelConditionalFormatType type, string text, OfficeColor? fillColor, bool stopIfTrue) {
            if (string.IsNullOrEmpty(text)) throw new ArgumentNullException(nameof(text));
            string firstCell = GetFirstCellReference(range);
            string literal = EscapeFormulaString(text);
            string formula;
            ExcelConditionalFormattingOperator op;
            if (type == ExcelConditionalFormatType.ContainsText) {
                formula = $"NOT(ISERROR(SEARCH(\"{literal}\",{firstCell})))";
                op = ExcelConditionalFormattingOperator.ContainsText;
            } else if (type == ExcelConditionalFormatType.NotContainsText) {
                formula = $"ISERROR(SEARCH(\"{literal}\",{firstCell}))";
                op = ExcelConditionalFormattingOperator.NotContains;
            } else if (type == ExcelConditionalFormatType.BeginsWith) {
                formula = $"LEFT({firstCell},LEN(\"{literal}\"))=\"{literal}\"";
                op = ExcelConditionalFormattingOperator.BeginsWith;
            } else if (type == ExcelConditionalFormatType.EndsWith) {
                formula = $"RIGHT({firstCell},LEN(\"{literal}\"))=\"{literal}\"";
                op = ExcelConditionalFormattingOperator.EndsWith;
            } else {
                throw new ArgumentOutOfRangeException(nameof(type), "Text conditional formatting requires ContainsText, NotContainsText, BeginsWith, or EndsWith.");
            }

            return AddConditionalRuleCore(range, type, rule => {
                rule.SetAttribute("text", text);
                rule.SetAttribute("operator", op.ToOpenXmlToken());
            }, new[] { formula }, stopIfTrue, fillColor);
        }

        internal ExcelConditionalFormat CreateConditionalBlanksRule(string range, bool containsBlanks, bool stopIfTrue) {
            string firstCell = GetFirstCellReference(range);
            ExcelConditionalFormatType type = containsBlanks ? ExcelConditionalFormatType.ContainsBlanks : ExcelConditionalFormatType.NotContainsBlanks;
            string formula = containsBlanks ? $"LEN(TRIM({firstCell}))=0" : $"LEN(TRIM({firstCell}))>0";
            return AddConditionalRuleCore(range, type, null, new[] { formula }, stopIfTrue, fillColor: null);
        }

        internal ExcelConditionalFormat CreateConditionalErrorsRule(string range, bool containsErrors, bool stopIfTrue) {
            string firstCell = GetFirstCellReference(range);
            ExcelConditionalFormatType type = containsErrors ? ExcelConditionalFormatType.ContainsErrors : ExcelConditionalFormatType.NotContainsErrors;
            string formula = containsErrors ? $"ISERROR({firstCell})" : $"NOT(ISERROR({firstCell}))";
            return AddConditionalRuleCore(range, type, null, new[] { formula }, stopIfTrue, fillColor: null);
        }

        internal ExcelConditionalFormat CreateConditionalTimePeriodRule(string range, ExcelConditionalTimePeriod timePeriod, OfficeColor? fillColor, bool stopIfTrue) {
            string firstCell = GetFirstCellReference(range);
            return AddConditionalRuleCore(range, ExcelConditionalFormatType.TimePeriod, rule => {
                rule.SetAttribute("timePeriod", timePeriod.ToOpenXmlToken());
            }, new[] { BuildTimePeriodFormula(firstCell, timePeriod) }, stopIfTrue, fillColor);
        }

        /// <summary>
        /// Lists data validation rules on the worksheet.
        /// </summary>
        public IReadOnlyList<ExcelDataValidation> GetDataValidations(string? a1Range = null) {
            (int r1, int c1, int r2, int c2)? filter = string.IsNullOrWhiteSpace(a1Range) ? null : ParseReferenceArgument(a1Range!);
            return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadDataValidations(worksheet, filter));
        }

        private static IReadOnlyList<ExcelDataValidation> ReadDataValidations(OfficeXmlNode worksheet, (int r1, int c1, int r2, int c2)? filter) {
            var result = new List<ExcelDataValidation>();
            foreach ((OfficeXmlNode validation, bool extended) in EnumerateDataValidationRules(worksheet)) {
                if (filter.HasValue && !ReferenceListOverlaps(ReadDataValidationReferences(validation, extended), filter.Value)) continue;
                result.Add(ReadDataValidationInfo(validation, extended));
            }

            return result;
        }

        /// <summary>
        /// Removes data validation rules, optionally restricted to a range.
        /// </summary>
        public void RemoveDataValidations(string? a1Range = null) {
            WriteLock(() => RemoveDataValidationsCore(a1Range));
        }

        /// <summary>
        /// Applies prompt/error-message metadata to existing validations that overlap the range.
        /// </summary>
        public void SetDataValidationMessages(string a1Range, ExcelDataValidationMessageOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            UpdateDataValidationsCore(a1Range, rule => {
                rule.PromptTitle = options.PromptTitle;
                rule.Prompt = options.Prompt;
                rule.ErrorTitle = options.ErrorTitle;
                rule.Error = options.Error;
                rule.ShowInputMessage = options.ShowInputMessage || !options.PreserveShowMessageFlags
                    && (!string.IsNullOrEmpty(options.Prompt) || !string.IsNullOrEmpty(options.PromptTitle));
                rule.ShowErrorMessage = options.ShowErrorMessage || !options.PreserveShowMessageFlags
                    && (!string.IsNullOrEmpty(options.Error) || !string.IsNullOrEmpty(options.ErrorTitle));
                if (options.ErrorStyle.HasValue) rule.ErrorStyle = options.ErrorStyle.Value;
                if (options.SuppressDropDown.HasValue) rule.SuppressDropDown = options.SuppressDropDown.Value;
            });
        }

        /// <summary>
        /// Changes existing data validation rules in place. Each rule that overlaps <paramref name="a1Range"/> is passed
        /// to <paramref name="update"/> with its current settings; change any of its type, operator, formulas,
        /// allow-blank and drop-down flags, error style and messages. The rule keeps the cells it covers
        /// (<see cref="ExcelDataValidation.Range"/> is not applied), and fields the callback leaves alone keep their values.
        /// </summary>
        /// <remarks>
        /// Formulas may start with <c>=</c>. A rule whose
        /// formulas refer to another worksheet is stored in the Office 2010 worksheet extension, as Excel stores it.
        /// </remarks>
        /// <param name="a1Range">A1 range overlapping the rules to update.</param>
        /// <param name="update">Synchronous mutation of each rule's current settings.</param>
        /// <exception cref="ArgumentException">An updated rule has an unknown token, a missing formula or a formula over 255 characters.</exception>
        public void UpdateDataValidations(string a1Range, Action<ExcelDataValidation> update) {
            ArgumentNullException.ThrowIfNull(update);
            UpdateDataValidationsCore(a1Range, update);
        }

        private void UpdateDataValidationsCore(string a1Range, Action<ExcelDataValidation> update) {
            var filter = ParseReferenceArgument(a1Range);
            WriteLock(() => {
                ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                var pending = new List<(OfficeXmlNode Rule, bool Extended, ExcelDataValidation Updated)>();
                foreach ((OfficeXmlNode validation, bool extended) in EnumerateDataValidationRules(worksheet)) {
                    if (!ReferenceListOverlaps(ReadDataValidationReferences(validation, extended), filter)) continue;
                    ExcelDataValidation current = ReadDataValidationInfo(validation, extended);
                    ExcelDataValidation updated = ReadDataValidationInfo(validation, extended);
                    update(updated);
                    if (SameDataValidationRule(current, updated)) continue;
                    ValidateDataValidationRule(updated, current);
                    pending.Add((validation, extended, updated));
                }

                if (pending.Count == 0) return;
                foreach ((OfficeXmlNode validation, bool extended, ExcelDataValidation updated) in pending) {
                    ReplaceDataValidationRule(validation, extended, updated);
                }
                RemoveEmptyDataValidationContainers(worksheet);
                part.SaveRoot();
            });
        }

        private ExcelConditionalFormat AddConditionalRuleCore(string range, ExcelConditionalFormatType type,
            Action<OfficeXmlNode>? configure, IReadOnlyList<string> formulas, bool stopIfTrue, OfficeColor? fillColor = null, int? priority = null) {
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            return AuthorStandardConditionalRule(range, type, priority, rule => {
                _excelDocument.EnsureWorkbookThemeAndStyles();
                rule.SetBooleanAttribute("stopIfTrue", stopIfTrue);
                configure?.Invoke(rule);
                if (fillColor.HasValue) rule.SetUInt32Attribute("dxfId", GetOrCreateDifferentialFillFormatId(fillColor.Value));
                foreach (string formula in formulas) AppendConditionalMarkup(rule, "formula").SetInnerText(formula);
            });
        }

        private uint GetOrCreateDifferentialFillFormatId(OfficeColor fillColor) {
            ExcelStyleColor value = ExcelStyleColor.From(fillColor, _excelDocument.EffectiveCreationTheme);
            return _excelDocument.EditConditionalDifferentialFormat(null, candidate => AddConditionalFill(candidate, value))!.Value;
        }

        private static bool IsDirectRgbSolidFillOnlyDifferentialStyle(
            OfficeXmlNode differential, OfficeXmlNode fill, OfficeXmlNode pattern, OfficeXmlNode foreground) {
            if (differential.Attributes().Count != 0 || differential.Children().Count != 1 || fill.IsNone
                || fill.Attributes().Count != 0 || fill.Children().Count != 1
                || pattern.Attributes().Any(attribute => attribute.NamespaceUri.Length != 0 || attribute.LocalName != "patternType")) {
                return false;
            }

            foreach (OfficeXmlNode child in pattern.Children()) {
                if (child.NamespaceId != ConditionalStylesNamespace || (child.LocalName != "fgColor" && child.LocalName != "bgColor")) return false;
            }
            return pattern.Children(ConditionalStylesNamespace, "fgColor").Count == 1
                && pattern.Children(ConditionalStylesNamespace, "bgColor").Count <= 1
                && foreground.Attribute("rgb") is string rgb && rgb.Length == 8
                && foreground.Attribute("indexed") == null && foreground.Attribute("theme") == null
                && foreground.Attribute("tint") == null && foreground.Attribute("auto") == null;
        }

        private static OfficeTextDecorationStyle? ReadDifferentialUnderline(OfficeXmlNode element) {
            if (element.IsNone) return null;
            if (ExcelTextFormattingTokens.TryParseOpenXmlValue(element.Attribute("val"), out OfficeTextDecorationStyle style))
                return style;
            return ReadDifferentialBoolean(element) == true ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        }

        private static bool? ReadDifferentialBoolean(OfficeXmlNode element) {
            if (element.IsNone) return null;
            string? value = element.Attributes()
                .FirstOrDefault(attribute => string.Equals(attribute.LocalName, "val", StringComparison.OrdinalIgnoreCase))
                .Value;
            return !string.Equals(value, "0", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(value, "false", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(value, "none", StringComparison.OrdinalIgnoreCase);
        }

        private static ExcelCellBorderInfo? RemoveDifferentialColorOnlyBorderSides(ExcelCellBorderInfo? border) {
            if (border == null) {
                return null;
            }

            ExcelBorderSideInfo? left = HasBorderStyle(border.Left) ? border.Left : null;
            ExcelBorderSideInfo? right = HasBorderStyle(border.Right) ? border.Right : null;
            ExcelBorderSideInfo? top = HasBorderStyle(border.Top) ? border.Top : null;
            ExcelBorderSideInfo? bottom = HasBorderStyle(border.Bottom) ? border.Bottom : null;
            ExcelBorderSideInfo? diagonal = HasBorderStyle(border.Diagonal) ? border.Diagonal : null;
            bool diagonalUp = diagonal != null && border.DiagonalUp;
            bool diagonalDown = diagonal != null && border.DiagonalDown;
            if (left == null && right == null && top == null && bottom == null && diagonal == null) {
                return null;
            }

            return new ExcelCellBorderInfo {
                Left = left,
                Right = right,
                Top = top,
                Bottom = bottom,
                Diagonal = diagonal,
                DiagonalUp = diagonalUp,
                DiagonalDown = diagonalDown
            };
        }

        private static bool HasBorderStyle(ExcelBorderSideInfo? side) {
            if (side == null || string.IsNullOrWhiteSpace(side.Style)) {
                return false;
            }

            return !string.Equals(side.Style, "none", StringComparison.OrdinalIgnoreCase);
        }

        internal uint AppendConditionalDifferentialFormat(OfficeXmlNode differentialFormat) =>
            _excelDocument.EditWorkbookStyles(styles => styles.AppendDifferentialFormat(differentialFormat));

        internal void SetLastConditionalFormattingRuleDifferentialFormatId(uint differentialFormatId) {
            foreach (OfficeXmlNode owner in SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "conditionalFormatting").Reverse()) {
                OfficeXmlNode rule = ReadConditionalRuleChildren(owner, extended: false).LastOrDefault();
                if (rule.IsNone) continue;
                rule.SetUInt32Attribute("dxfId", differentialFormatId);
                break;
            }
        }

        internal void SetConditionalFormattingRuleDifferentialFormatId(string range, int priority, ExcelConditionalFormatType type, uint differentialFormatId) {
            OfficeXmlNode rule = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "conditionalFormatting")
                .Where(owner => owner.Attribute("sqref") == range)
                .SelectMany(owner => ReadConditionalRuleChildren(owner, extended: false))
                .Where(rule => rule.Attribute("type") == type.ToOpenXmlToken())
                .LastOrDefault(rule => rule.Int32Attribute("priority") == priority);
            if (rule.Exists) rule.SetUInt32Attribute("dxfId", differentialFormatId);
        }

        private static string GetFirstCellReference(string range) {
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            SpreadsheetReferenceSequence syntax = SpreadsheetReferenceSequence.Parse(
                range, SpreadsheetAddressDialect.ExcelA1);
            SpreadsheetCellReference start = syntax.References[0].Start;
            if (!start.IsCell) throw new ArgumentException("Conditional formatting requires a cell reference.", nameof(range));
            return ExcelA1.CellReference(checked((int)start.Row!.Value), start.Column!.Value);
        }

        private static string EscapeFormulaString(string value) {
            return value.Replace("\"", "\"\"");
        }

        internal static string BuildTimePeriodFormula(string firstCell, ExcelConditionalTimePeriod timePeriod) {
            string day = $"FLOOR({firstCell},1)";
            if (timePeriod == ExcelConditionalTimePeriod.Yesterday) return $"{day}=TODAY()-1";
            if (timePeriod == ExcelConditionalTimePeriod.Today) return $"{day}=TODAY()";
            if (timePeriod == ExcelConditionalTimePeriod.Tomorrow) return $"{day}=TODAY()+1";
            if (timePeriod == ExcelConditionalTimePeriod.Last7Days) return $"AND(TODAY()-FLOOR({firstCell},1)<=6,FLOOR({firstCell},1)<=TODAY())";
            if (timePeriod == ExcelConditionalTimePeriod.LastWeek) return $"AND({day}>=TODAY()-WEEKDAY(TODAY(),2)-6,{day}<=TODAY()-WEEKDAY(TODAY(),2))";
            if (timePeriod == ExcelConditionalTimePeriod.ThisWeek) return $"AND({day}>=TODAY()-WEEKDAY(TODAY(),2)+1,{day}<=TODAY()-WEEKDAY(TODAY(),2)+7)";
            if (timePeriod == ExcelConditionalTimePeriod.NextWeek) return $"AND({day}>=TODAY()-WEEKDAY(TODAY(),2)+8,{day}<=TODAY()-WEEKDAY(TODAY(),2)+14)";
            if (timePeriod == ExcelConditionalTimePeriod.LastMonth) return $"AND({day}>=DATE(YEAR(TODAY()),MONTH(TODAY())-1,1),{day}<DATE(YEAR(TODAY()),MONTH(TODAY()),1))";
            if (timePeriod == ExcelConditionalTimePeriod.ThisMonth) return $"AND({day}>=DATE(YEAR(TODAY()),MONTH(TODAY()),1),{day}<DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))";
            if (timePeriod == ExcelConditionalTimePeriod.NextMonth) return $"AND({day}>=DATE(YEAR(TODAY()),MONTH(TODAY())+1,1),{day}<DATE(YEAR(TODAY()),MONTH(TODAY())+2,1))";

            return $"{day}=TODAY()";
        }

        private void ClearConditionalFormattingCore(string? a1Range) {
            bool changed = ClearOffice2010ConditionalFormattingCore(a1Range);
            if (string.IsNullOrWhiteSpace(a1Range)) {
                foreach (OfficeXmlNode conditional in SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "conditionalFormatting").ToList()) {
                    RemoveConditionalRuleOwner(conditional, extended: false);
                    changed = true;
                }
            } else {
                var filter = ParseReferenceArgument(a1Range!);
                foreach (OfficeXmlNode conditional in SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "conditionalFormatting").ToList()) {
                    string range = conditional.Attribute("sqref") ?? string.Empty;
                    if (!TryRemoveReferenceOverlap(range, filter, out var remaining)) {
                        continue;
                    }

                    if (remaining.Count == 0) {
                        RemoveConditionalRuleOwner(conditional, extended: false);
                        changed = true;
                    } else {
                        string replacement = string.Join(" ", remaining);
                        conditional.SetAttribute("sqref", replacement);
                        RemapConditionalFormattingAnchorFormulas(conditional, range, replacement);
                        changed = true;
                    }
                }
            }

            if (changed) {
                Persistence.LastConditionalFormattingPriority = 0;
            }
        }

        private void RemoveDataValidationsCore(string? a1Range) {
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            (int r1, int c1, int r2, int c2)? filter = string.IsNullOrWhiteSpace(a1Range) ? null : ParseReferenceArgument(a1Range!);
            bool changed = false;
            foreach ((OfficeXmlNode rule, bool extended) in EnumerateDataValidationRules(worksheet).ToList()) {
                if (!filter.HasValue) {
                    rule.Remove();
                    changed = true;
                } else if (TryRemoveReferenceOverlap(ReadDataValidationReferences(rule, extended), filter.Value, out var remaining)) {
                    if (remaining.Count == 0) {
                        rule.Remove();
                    } else if (extended) {
                        rule.Child(ExcelFormulaNamespace, "sqref").SetInnerText(string.Join(" ", remaining));
                    } else {
                        rule.SetAttribute("sqref", string.Join(" ", remaining));
                    }
                    changed = true;
                }
            }

            if (changed) {
                RemoveEmptyDataValidationContainers(worksheet);
                part.SaveRoot();
            }
        }

        private int TakeConditionalFormattingPriority(int? priority) {
            if (priority is not > 0) return GetNextConditionalFormattingPriority();
            int given = priority.Value;
            // The next rule without a priority still has to follow this one.
            if (given > Persistence.LastConditionalFormattingPriority) Persistence.LastConditionalFormattingPriority = 0;
            return given;
        }

        private int GetNextConditionalFormattingPriority() {
            if (Persistence.LastConditionalFormattingPriority is > 0 and < int.MaxValue) return ++Persistence.LastConditionalFormattingPriority;
            // Rules without a usable priority apply last, so they need their numbers before the new rule gets the next one.
            RepairConditionalFormattingPriorities();
            int highest = ReadHighestPriority();
            if (highest == int.MaxValue) {
                RepairConditionalFormattingPriorities(renumber: true);
                highest = ReadHighestPriority();
            }
            return Persistence.LastConditionalFormattingPriority = highest + 1;

            int ReadHighestPriority() => EnumerateAttachedConditionalFormattingRules()
                .Select(static rule => rule.Int32Attribute("priority") ?? 0).DefaultIfEmpty(0).Max();
        }

        private static ReferenceListEnumerable SplitReferenceList(string referenceList) {
            return new ReferenceListEnumerable(referenceList);
        }

        private static (int r1, int c1, int r2, int c2) ParseReferenceArgument(string reference) {
            if (TryParseReference(reference, out var bounds)) {
                return bounds;
            }

            throw new ArgumentException($"Invalid A1 reference '{reference}'.");
        }

        private static bool ReferenceListOverlaps(string referenceList, (int r1, int c1, int r2, int c2) filter) {
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (TryParseReference(part, out var bounds) && RangesOverlapInclusive(filter, bounds)) {
                    return true;
                }
            }

            return false;
        }

        private static bool ReferenceListOverlaps(
            string referenceList,
            (int r1, int c1, int r2, int c2) filter,
            int maximumReferences,
            out bool truncated) {
            int examined = 0;
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (examined++ >= maximumReferences) {
                    truncated = true;
                    return false;
                }
                if (TryParseReference(part, out var bounds) && RangesOverlapInclusive(filter, bounds)) {
                    truncated = false;
                    return true;
                }
            }

            truncated = false;
            return false;
        }

        private static bool TryRemoveReferenceOverlap(string referenceList, (int r1, int c1, int r2, int c2) filter, out List<string> remaining) {
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (TryParseReference(part, out var bounds) && RangesOverlapInclusive(bounds, filter)) {
                    remaining = RemoveReferenceOverlapAfterOverlap(referenceList, filter);
                    return true;
                }
            }

            remaining = new List<string>(0);
            return false;
        }

        private static List<string> RemoveReferenceOverlapAfterOverlap(string referenceList, (int r1, int c1, int r2, int c2) filter) {
            var remaining = new List<string>();
            foreach (ReferenceListPart part in SplitReferenceList(referenceList)) {
                if (!TryParseReference(part, out var bounds)) {
                    remaining.Add(part.ToString());
                    continue;
                }

                if (!RangesOverlapInclusive(bounds, filter)) {
                    remaining.Add(part.ToString());
                    continue;
                }

                AppendRangeDifference(remaining, bounds, filter);
            }

            return remaining;
        }

        private static void AppendRangeDifference(List<string> references, (int r1, int c1, int r2, int c2) source, (int r1, int c1, int r2, int c2) remove) {
            if (!RangesOverlapInclusive(source, remove)) {
                references.Add(ToReference(source.r1, source.c1, source.r2, source.c2));
                return;
            }

            int ir1 = Math.Max(source.r1, remove.r1);
            int ic1 = Math.Max(source.c1, remove.c1);
            int ir2 = Math.Min(source.r2, remove.r2);
            int ic2 = Math.Min(source.c2, remove.c2);

            if (source.r1 < ir1) {
                references.Add(ToReference(source.r1, source.c1, ir1 - 1, source.c2));
            }

            if (ir2 < source.r2) {
                references.Add(ToReference(ir2 + 1, source.c1, source.r2, source.c2));
            }

            if (source.c1 < ic1) {
                references.Add(ToReference(ir1, source.c1, ir2, ic1 - 1));
            }

            if (ic2 < source.c2) {
                references.Add(ToReference(ir1, ic2 + 1, ir2, source.c2));
            }
        }

        private readonly struct ReferenceListEnumerable {
            private readonly string _text;

            public ReferenceListEnumerable(string text) {
                _text = text;
            }

            public ReferenceListEnumerator GetEnumerator() {
                return new ReferenceListEnumerator(_text);
            }
        }

        private struct ReferenceListEnumerator {
            private readonly string _text;
            private int _index;

            public ReferenceListEnumerator(string text) {
                _text = text;
                _index = 0;
                Current = default;
            }

            public ReferenceListPart Current { get; private set; }

            public bool MoveNext() {
                int length = _text.Length;
                int start = _index;
                while (start < length && _text[start] == ' ') {
                    start++;
                }

                if (start >= length) {
                    _index = length;
                    Current = default;
                    return false;
                }

                int end = start + 1;
                while (end < length && _text[end] != ' ') {
                    end++;
                }

                _index = end + 1;
                Current = new ReferenceListPart(_text, start, end - start);
                return true;
            }
        }

        private readonly struct ReferenceListPart {
            public ReferenceListPart(string text, int start, int length) {
                Text = text;
                Start = start;
                Length = length;
            }

            public string Text { get; }

            public int Start { get; }

            public int Length { get; }

            public override string ToString() {
                return Start == 0 && Length == Text.Length ? Text : Text.Substring(Start, Length);
            }

            public void AppendTo(StringBuilder builder) {
                builder.Append(Text, Start, Length);
            }
        }
    }
}
