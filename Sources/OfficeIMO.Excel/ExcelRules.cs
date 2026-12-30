using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Identifies the SpreadsheetML surface that owns a conditional-formatting rule.
    /// </summary>
    public enum ExcelConditionalFormattingSource {
        /// <summary>The rule is stored in the standard worksheet conditional-formatting collection.</summary>
        Standard,
        /// <summary>The rule is stored in the Office 2010 conditional-formatting extension collection.</summary>
        Office2010Extension
    }

    /// <summary>
    /// Format-neutral conditional-formatting rule model. Instances returned by a worksheet
    /// are editable and can be applied through <see cref="ExcelSheet.UpdateConditionalFormattingRule"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConditionalFormat {
        private IReadOnlyList<string> _formulas = Array.Empty<string>();
        private IReadOnlyList<OfficeColor?> _colorScaleColors = Array.Empty<OfficeColor?>();
        private IReadOnlyList<ExcelConditionalFormatThreshold> _colorScaleThresholds = Array.Empty<ExcelConditionalFormatThreshold>();
        private IReadOnlyList<ExcelConditionalFormatThreshold> _dataBarThresholds = Array.Empty<ExcelConditionalFormatThreshold>();
        private IReadOnlyList<ExcelConditionalIconSetThreshold> _iconSetThresholds = Array.Empty<ExcelConditionalIconSetThreshold>();
        private IReadOnlyList<ExcelConditionalFormatIcon> _customIcons = Array.Empty<ExcelConditionalFormatIcon>();

        /// <summary>Gets the SpreadsheetML surface that owns the rule.</summary>
        public ExcelConditionalFormattingSource Source { get; set; }
        /// <summary>Gets the persistent extension rule identifier when the imported rule provides one.</summary>
        public string? ExtensionId { get; internal set; }
        /// <summary>Gets whether markup not projected by this model is attached to the rule or its container and will be preserved by lifecycle edits.</summary>
        public bool HasPreservedUnknownMarkup { get; internal set; }
        /// <summary>Gets or sets the A1 range covered by the rule.</summary>
        public string Range { get; set; } = string.Empty;
        /// <summary>
        /// Gets or sets the rule type. An imported rule whose type this model does not recognize reports null;
        /// its stored type is preserved while the property stays null.
        /// </summary>
        public ExcelConditionalFormatType? Type { get; set; }
        /// <summary>Gets or sets the comparison operator. An unrecognized imported operator reports null and is preserved while the property stays null.</summary>
        public ExcelConditionalFormattingOperator? Operator { get; set; }
        /// <summary>Gets or sets the text payload attached to a text conditional-formatting rule.</summary>
        public string? Text { get; set; }
        /// <summary>Gets or sets the relative time period of a time-period rule. An unrecognized imported period reports null and is preserved while the property stays null.</summary>
        public ExcelConditionalTimePeriod? TimePeriod { get; set; }
        /// <summary>Gets or sets the rule priority, where 1 applies first. A new rule with 0 applies after the existing rules of the sheet.</summary>
        public int Priority { get; set; }
        /// <summary>Gets or sets whether evaluation stops when the rule is true.</summary>
        public bool StopIfTrue { get; set; }
        /// <summary>Gets or sets the differential format id attached to the rule, when present.</summary>
        public uint? DifferentialFormatId { get; set; }
        /// <summary>Gets whether the differential format contains only a solid fill with a direct RGB foreground color.</summary>
        public bool IsDirectRgbSolidFillOnlyDifferentialStyle { get; internal set; }
        /// <summary>Gets or sets the resolved fill color from the rule's differential format, when present.</summary>
        public OfficeColor? DifferentialFillColor { get; set; }
        /// <summary>Gets or sets the resolved font color from the rule's differential format, when present.</summary>
        public OfficeColor? DifferentialFontColor { get; set; }
        /// <summary>Gets or sets whether the rule's differential format requests bold text, when present.</summary>
        public bool? DifferentialFontBold { get; set; }
        /// <summary>Gets or sets whether the rule's differential format requests italic text, when present.</summary>
        public bool? DifferentialFontItalic { get; set; }
        /// <summary>Gets or sets whether the rule's differential format requests underlined text, when present.</summary>
        public bool? DifferentialFontUnderline {
            get => DifferentialFontUnderlineStyle is { } style ? style != OfficeTextDecorationStyle.None : null;
            set {
                if (value != true || DifferentialFontUnderline != true)
                    DifferentialFontUnderlineStyle = value switch {
                        true => OfficeTextDecorationStyle.Single,
                        false => OfficeTextDecorationStyle.None,
                        null => null
                    };
            }
        }
        private OfficeTextDecorationStyle? _differentialFontUnderlineStyle;
        /// <summary>Gets or sets the exact underline in the differential format. Null inherits the cell formatting.</summary>
        public OfficeTextDecorationStyle? DifferentialFontUnderlineStyle {
            get => _differentialFontUnderlineStyle;
            set {
                if (value.HasValue) _ = value.Value.ToOpenXmlToken();
                _differentialFontUnderlineStyle = value;
            }
        }
        /// <summary>Gets or sets whether the rule's differential format requests struck-through text, when present.</summary>
        public bool? DifferentialFontStrikethrough { get; set; }
        /// <summary>Gets or sets the rule's differential format font family, when present.</summary>
        public string? DifferentialFontName { get; set; }
        /// <summary>Gets or sets the rule's physical differential font size, when present. Authored sizes must be between 1 and 409 points.</summary>
        public OfficeLength? DifferentialFontSize { get; set; }

        /// <summary>Number format the rule applies to the cells it matches.</summary>
        internal (uint Id, string Code)? DifferentialNumberFormat { get; set; }
        /// <summary>Gets or sets the rule's differential format border, when present.</summary>
        public ExcelCellBorderInfo? DifferentialBorder { get; set; }
        /// <summary>Gets or sets formulas attached to the rule. The setter copies the supplied list.</summary>
        public IReadOnlyList<string> Formulas {
            get => _formulas;
            set => _formulas = Copy(value);
        }
        /// <summary>
        /// Gets or sets colors attached to a color-scale rule, in rule order. A null entry in an imported rule
        /// represents a theme, indexed, or automatic color that remains preserved unless replaced. The setter copies the supplied list.
        /// </summary>
        public IReadOnlyList<OfficeColor?> ColorScaleColors {
            get => _colorScaleColors;
            set => _colorScaleColors = Copy(value);
        }
        /// <summary>Gets or sets color-scale thresholds in rule order. The setter copies the supplied list.</summary>
        public IReadOnlyList<ExcelConditionalFormatThreshold> ColorScaleThresholds {
            get => _colorScaleThresholds;
            set => _colorScaleThresholds = Copy(value);
        }
        /// <summary>Gets or sets the fill color of a data-bar rule. Null for an imported theme, indexed, or automatic color, which is preserved.</summary>
        public OfficeColor? DataBarColor { get; set; }
        /// <summary>Gets or sets data-bar thresholds in rule order. The setter copies the supplied list.</summary>
        public IReadOnlyList<ExcelConditionalFormatThreshold> DataBarThresholds {
            get => _dataBarThresholds;
            set => _dataBarThresholds = Copy(value);
        }
        /// <summary>Gets or sets whether the data-bar rule displays the underlying cell value.</summary>
        public bool DataBarShowValue { get; set; } = true;
        /// <summary>Gets or sets the minimum data-bar length percentage for Office extension rules.</summary>
        public uint? DataBarMinimumLength { get; set; }
        /// <summary>Gets or sets the maximum data-bar length percentage for Office extension rules.</summary>
        public uint? DataBarMaximumLength { get; set; }
        /// <summary>Gets or sets whether an Office extension data bar has a border.</summary>
        public bool? DataBarBorder { get; set; }
        /// <summary>Gets or sets whether an Office extension data bar uses a gradient fill.</summary>
        public bool? DataBarGradient { get; set; }
        /// <summary>Gets or sets the Office extension data-bar direction.</summary>
        public ExcelDataBarDirection? DataBarDirection { get; set; }
        /// <summary>Gets or sets the Office extension data-bar axis position.</summary>
        public ExcelDataBarAxisPosition? DataBarAxisPosition { get; set; }
        /// <summary>Gets or sets whether negative bars reuse the positive fill color.</summary>
        public bool? DataBarNegativeColorSameAsPositive { get; set; }
        /// <summary>Gets or sets whether negative bar borders reuse the positive border color.</summary>
        public bool? DataBarNegativeBorderColorSameAsPositive { get; set; }
        /// <summary>Gets or sets the data-bar border color.</summary>
        public OfficeColor? DataBarBorderColor { get; set; }
        /// <summary>Gets or sets the negative data-bar fill color.</summary>
        public OfficeColor? DataBarNegativeColor { get; set; }
        /// <summary>Gets or sets the negative data-bar border color.</summary>
        public OfficeColor? DataBarNegativeBorderColor { get; set; }
        /// <summary>Gets or sets the data-bar axis color.</summary>
        public OfficeColor? DataBarAxisColor { get; set; }
        /// <summary>Gets or sets the icon-set family of an icon-set rule. An unrecognized imported family reports null and is preserved while the property stays null.</summary>
        public ExcelIconSet? IconSet { get; set; }
        /// <summary>Gets or sets whether the icon-set rule displays the underlying cell value.</summary>
        public bool IconSetShowValue { get; set; } = true;
        /// <summary>Gets or sets whether the icon-set rule reverses icon order.</summary>
        public bool IconSetReverse { get; set; }
        /// <summary>Gets or sets whether an Office extension icon set interprets thresholds as percentages.</summary>
        public bool? IconSetPercent { get; set; }
        /// <summary>Gets or sets whether an Office extension icon set uses explicit custom icons.</summary>
        public bool? IconSetCustom { get; set; }
        /// <summary>Gets or sets icon-set thresholds in rule order. The setter copies the supplied list.</summary>
        public IReadOnlyList<ExcelConditionalIconSetThreshold> IconSetThresholds {
            get => _iconSetThresholds;
            set => _iconSetThresholds = Copy(value);
        }
        /// <summary>Gets or sets custom icon references in rule order. The setter copies the supplied list.</summary>
        public IReadOnlyList<ExcelConditionalFormatIcon> CustomIcons {
            get => _customIcons;
            set => _customIcons = Copy(value);
        }
        /// <summary>Gets or sets the top/bottom rule rank, when present.</summary>
        public uint? TopBottomRank { get; set; }
        /// <summary>Gets or sets whether the top/bottom rule selects bottom values.</summary>
        public bool TopBottomBottom { get; set; }
        /// <summary>Gets or sets whether the top/bottom rule rank is a percentage.</summary>
        public bool TopBottomPercent { get; set; }
        /// <summary>Gets or sets whether the above-average rule selects values above the average.</summary>
        public bool AboveAverageAbove { get; set; } = true;
        /// <summary>Gets or sets whether the above-average rule includes values equal to the average.</summary>
        public bool AboveAverageEqual { get; set; }
        /// <summary>Gets or sets the standard-deviation threshold for above-average rules, when present.</summary>
        public int? AboveAverageStdDev { get; set; }

        internal ExcelSheet? OwnerSheet { get; set; }
        internal OfficeXmlNode OwnerContainer { get; set; }
        internal OfficeXmlNode BackingRule { get; set; }
        internal string? ProjectedFormulaSignature { get; set; }
        internal string? ProjectedVisualSignature { get; set; }
        internal string? ProjectedStyleSignature { get; set; }
        internal int ProjectedPriority { get; set; }
        internal string? ProjectedType { get; set; }
        /// <summary>Stored type token the enum cannot represent; written back while <see cref="Type"/> is null.</summary>
        internal string? UnrecognizedTypeToken { get; set; }
        internal string? UnrecognizedOperatorToken { get; set; }
        internal string? UnrecognizedTimePeriodToken { get; set; }
        internal string? UnrecognizedIconSetToken { get; set; }

        /// <summary>The type token written for this rule: the enum value, or the preserved imported token.</summary>
        internal string? TypeToken => Type?.ToOpenXmlToken() ?? UnrecognizedTypeToken;

        private static IReadOnlyList<T> Copy<T>(IReadOnlyList<T>? value) =>
            value == null || value.Count == 0 ? Array.Empty<T>() : value.ToArray();
    }

    /// <summary>
    /// Threshold metadata for a conditional-formatting value object.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConditionalFormatThreshold {
        /// <summary>Gets or sets the threshold type.</summary>
        public ExcelConditionalFormatThresholdType Type { get; set; }
        /// <summary>Gets or sets the raw threshold value, when present.</summary>
        public string? Value { get; set; }
    }

    /// <summary>
    /// Threshold metadata for a conditional-formatting icon-set rule.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConditionalIconSetThreshold {
        /// <summary>Gets or sets the threshold type.</summary>
        public ExcelConditionalFormatThresholdType Type { get; set; }
        /// <summary>Gets or sets the raw threshold value, when present.</summary>
        public string? Value { get; set; }
        /// <summary>Gets or sets whether values equal to the threshold are included in the higher icon bucket.</summary>
        public bool GreaterThanOrEqual { get; set; } = true;
    }

    /// <summary>
    /// Identifies an icon used by a custom Office extension icon-set rule.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConditionalFormatIcon {
        /// <summary>Gets or sets the icon-set family. <see cref="ExcelIconSet.NoIcons"/> hides the icon.</summary>
        public ExcelIconSet IconSet { get; set; }
        /// <summary>Gets or sets the zero-based icon identifier within the family.</summary>
        public uint IconId { get; set; }
    }

    /// <summary>
    /// A data validation rule as stored on the worksheet. <see cref="ExcelSheet.GetDataValidations"/> returns copies;
    /// <see cref="ExcelSheet.UpdateDataValidations"/> passes one to its callback to change the rule in place.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelDataValidation {
        /// <summary>Gets or sets the A1 range covered by the validation; several areas are separated by spaces.</summary>
        public string Range { get; set; } = string.Empty;
        /// <summary>Gets the A1 areas in <see cref="Range"/>, one entry per space-separated area.</summary>
        public IReadOnlyList<string> Ranges => Range.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        /// <summary>Gets or sets the validation type.</summary>
        public ExcelDataValidationType Type { get; set; }
        /// <summary>Gets or sets the validation operator. Null uses the default, between.</summary>
        public ExcelDataValidationOperator? Operator { get; set; }
        /// <summary>Gets or sets whether blank values are allowed.</summary>
        public bool AllowBlank { get; set; }
        /// <summary>Gets or sets whether Excel should hide the in-cell dropdown for list validations.</summary>
        public bool SuppressDropDown { get; set; }
        /// <summary>Gets or sets the validation error alert style. Null uses the default, stop.</summary>
        public ExcelDataValidationErrorStyle? ErrorStyle { get; set; }
        /// <summary>Gets or sets whether Excel should show the input prompt.</summary>
        public bool ShowInputMessage { get; set; }
        /// <summary>
        /// Gets or sets whether Excel shows the error alert for a value outside the rule. Only the Stop style of
        /// <see cref="ErrorStyle"/>, the default, rejects the value; the others let the user keep it. New rules have
        /// this on. When it is off, Excel accepts any value. A rule read from a file has the setting of the file.
        /// </summary>
        public bool ShowErrorMessage { get; set; } = true;
        /// <summary>Gets or sets the first validation formula.</summary>
        public string? Formula1 { get; set; }
        /// <summary>Gets or sets the second validation formula.</summary>
        public string? Formula2 { get; set; }
        /// <summary>Gets or sets the input prompt title.</summary>
        public string? PromptTitle { get; set; }
        /// <summary>Gets or sets the input prompt text.</summary>
        public string? Prompt { get; set; }
        /// <summary>Gets or sets the error title.</summary>
        public string? ErrorTitle { get; set; }
        /// <summary>Gets or sets the error text.</summary>
        public string? Error { get; set; }
    }

    /// <summary>
    /// User-facing prompt/error options for data validation.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelDataValidationMessageOptions {
        /// <summary>Gets or sets the input prompt title.</summary>
        public string? PromptTitle { get; set; }
        /// <summary>Gets or sets the input prompt text.</summary>
        public string? Prompt { get; set; }
        /// <summary>Gets or sets the validation error title.</summary>
        public string? ErrorTitle { get; set; }
        /// <summary>Gets or sets the validation error text.</summary>
        public string? Error { get; set; }
        /// <summary>Gets or sets whether Excel should show the input prompt.</summary>
        public bool ShowInputMessage { get; set; }
        /// <summary>
        /// Gets or sets whether to switch on the error alert for values outside the rule. Excel then rejects them with the Stop
        /// style, and lets the user keep them with the Warning and Information styles. Error text switches
        /// the alert on as well. False leaves the setting of the rule alone, unless <see cref="PreserveShowMessageFlags"/> is on.
        /// </summary>
        public bool ShowErrorMessage { get; set; }
        /// <summary>
        /// Gets or sets whether <see cref="ShowInputMessage"/> and <see cref="ShowErrorMessage"/> are applied exactly,
        /// even when message text is present. With it, a false <see cref="ShowErrorMessage"/> switches the error alert off. By
        /// default, a flag or non-empty text shows a message, and an error alert that is already on stays on.
        /// </summary>
        public bool PreserveShowMessageFlags { get; set; }
        /// <summary>Gets or sets the validation error alert style.</summary>
        public ExcelDataValidationErrorStyle? ErrorStyle { get; set; }
        /// <summary>Gets or sets whether Excel should hide the in-cell dropdown for list validations. Leave null to preserve the existing value.</summary>
        public bool? SuppressDropDown { get; set; }
    }
}
