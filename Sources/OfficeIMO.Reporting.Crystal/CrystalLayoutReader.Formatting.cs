using System.Globalization;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private const string GroupPercentageFormat = @"#,##0.00\%";
    private static readonly byte[] FitToBoxObjectFormatTail = [
        0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0,
        0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 11, .. System.Text.Encoding.ASCII.GetBytes("Fit to box\0")
    ];
    private readonly record struct ObjectVisibility(bool Suppressed, CrystalPrintCondition? Condition, CrystalPrintCondition? DisplayString,
        string? ToolTip, string? Hyperlink, bool FixedFooterParagraph, bool AlternateAlignment);

    private int ReadObjectFormat(CrystalRecordReader records, out bool canGrow, byte[]? expectedTail = null,
        int conditionCount = 14, bool allowZeroExtension = false, bool allowLegacyProperties = false, int sizingOption = 1) =>
        ReadObjectFormat(records, out canGrow, out _, false, expectedTail, conditionCount, allowZeroExtension,
            allowLegacyProperties: allowLegacyProperties, sizingOption: sizingOption);

    private int ReadObjectFormat(CrystalRecordReader records, out bool canGrow, out ObjectVisibility visibility,
        bool supportsVisibility, byte[]? expectedTail = null, int conditionCount = 14, bool allowZeroExtension = false,
        bool validateGrowthOptions = false, bool supportsDisplayString = false, bool allowLegacyProperties = false,
        bool supportsToolTip = false, bool repositorySnapshot = false, int sizingOption = 1, bool allowAlternateAlignment = false, bool hierarchyHeader = false) =>
        ReadObjectFormatProperties(records.ReadRecord(0x00fd, Schema), out canGrow, out visibility, supportsVisibility,
            expectedTail, conditionCount, allowZeroExtension, validateGrowthOptions, supportsDisplayString,
            allowLegacyProperties, supportsToolTip, repositorySnapshot, sizingOption, allowAlternateAlignment, hierarchyHeader);

    private int ReadObjectFormatProperties(CrystalRecordReader wrapper, out bool canGrow, out ObjectVisibility visibility,
        bool supportsVisibility, byte[]? expectedTail, int conditionCount = 14, bool allowZeroExtension = false,
        bool validateGrowthOptions = false, bool supportsDisplayString = false, bool allowLegacyProperties = false,
        bool supportsToolTip = false, bool repositorySnapshot = false, int sizingOption = 1, bool allowAlternateAlignment = false,
        bool hierarchyHeader = false, bool horizontalLine = false) {
        var format = wrapper.ReadRecord(0x00fc, Schema);
        int visible = format.ReadUInt16();
        Require(visible == 1 || (supportsVisibility && visible == 0), "Suppressed object");
        int alignment = format.ReadNarrow();
        int secondaryAlignment = format.ReadNarrow();
        bool alternate = allowAlternateAlignment && alignment == 2 && secondaryAlignment == 7;
        Require(alignment is >= 0 and <= 3 && (secondaryAlignment == 6 || alternate), "Object alignment");
        Require(format.ReadUInt16() == sizingOption && format.ReadUInt16() == 0, "Object sizing options");
        int grow = format.ReadUInt16();
        Require(grow is 0 or 1, "Growing object");
        canGrow = grow == 1;
        Require(ReadString(format).Length == 0, "Object hyperlink, rotation, or style");
        string target = ReadString(format);
        Require((target.Length == 0 || repositorySnapshot)
            && format.ReadUInt16() == 0 && ReadString(format).Length == 0, "Object hyperlink, rotation, or style");
        string? hyperlink = null;
        string? linkHint = null;
        if (target.Length != 0) {
            Require(visible == 1 && !canGrow, "Repository hyperlink object visibility or sizing");
            (hyperlink, linkHint) = ReadRepositoryHyperlink(target, format);
        } else if (repositorySnapshot && !canGrow) {
            Require(format.Remaining == 0, "Repository text hyperlink options without a target");
        }
        if (allowLegacyProperties && UsesLegacyPositionedLayout && wrapper.Remaining == 11 * 8) {
            Require(visible == 1 && !canGrow && format.Matches(AnchoredObjectFormatTail), "Legacy object formatting");
            ReadUnsetReferences(wrapper, 11);
            visibility = default;
            return alignment;
        }
        if (horizontalLine && format.Remaining > 0) ReadObjectSizeOptions(format, box: false);
        bool fixedFooterParagraph = false;
        if (canGrow && validateGrowthOptions) {
            fixedFooterParagraph = repositorySnapshot && visible == 1 && alignment == 1
                && format.Matches([0, 0, 0, 1, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]);
            bool hierarchyText = hierarchyHeader && visible == 1 && alignment == 1
                && format.Remaining == FitToBoxObjectFormatTail.Length;
            Require(fixedFooterParagraph || (hierarchyText ? format.Matches(FitToBoxObjectFormatTail) : format.Consume([0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0])
                && (format.Remaining == 0 || format.Matches([0, 0]))), "Growing text object options");
        }
        Require(expectedTail is null || (format.Consume(expectedTail)
            && (format.Remaining == 0 || (allowZeroExtension && format.Matches([0, 0])))), "Extended object formatting");
        var condition = supportsVisibility ? ReadPrintProperty(wrapper, CrystalPrintProperty.ObjectVisibility) : null;
        Require(hyperlink is null || condition is null, "Hyperlink on a conditional repository object");
        int nextProperty = supportsVisibility ? 1 : 0;
        string? toolTip = null;
        if (supportsToolTip) {
            const int toolTipSlot = 6;
            ReadUnsetReferences(wrapper, toolTipSlot - nextProperty);
            toolTip = ReadPrintProperty(wrapper, CrystalPrintProperty.ToolTip)?.ToolTip;
            Require(toolTip is null || (visible == 1 && condition is null), "Tooltip on a suppressed or conditional object");
            nextProperty = toolTipSlot + 1;
        }
        CrystalPrintCondition? displayString = null;
        if (supportsDisplayString) {
            const int displayStringSlot = 10;
            ReadUnsetReferences(wrapper, displayStringSlot - nextProperty);
            displayString = ReadPrintProperty(wrapper, CrystalPrintProperty.DisplayString);
            nextProperty = displayStringSlot + 1;
        }
        ReadUnsetReferences(wrapper, conditionCount - nextProperty);
        visibility = new ObjectVisibility(visible == 0, condition, displayString, toolTip ?? linkHint, hyperlink, fixedFooterParagraph, alternate);
        Require(wrapper.Remaining == 0, "Extra conditional object properties");
        return alignment;
    }

    internal readonly record struct TextBorder(ReportLineStyle Top, ReportLineStyle Bottom, bool Frame, bool Shadow, int? Fill, int? Rgb);

    private TextBorder ReadTextBorder(CrystalRecordReader records, bool chartObject = false) {
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = ReadBorderProperties(wrapper, chartObject);
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0, "Extra conditional border properties");
        return border;
    }

    internal static TextBorder ReadBorderProperties(CrystalRecordReader wrapper, bool chartObject) {
        var border = wrapper.ReadRecord(0x00ec, Schema);
        int left = border.ReadNarrow();
        int right = border.ReadNarrow();
        int top = border.ReadNarrow();
        int bottom = border.ReadNarrow();
        Require(top is >= 0 and <= 2 && bottom is >= 0 and <= 2, "Unqualified horizontal border");
        bool frame = left == 1 && right == 1 && top == 1 && bottom == 1;
        Require(frame || (left == 0 && right == 0), "Vertical object border");
        Require(border.ReadUInt16() == 0 && border.ReadUInt16() == 0, "Compacted border");
        int shadow = border.ReadUInt16();
        Require(shadow == 0 || (frame && shadow == 1), "Object shadow");
        int color = border.ReadInt32();
        bool hasVisibleBorder = frame || top != 0 || bottom != 0;
        Require(color <= 0xffffff, "Unqualified border color");
        int background = border.ReadSignedInt32();
        Require(background == -1 || background is >= 0 and <= 0xffffff, "Object background color");
        Require(border.Matches([0, 0, 0, 20, 1, 0, chartObject ? (byte)0 : (byte)1, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            "Unqualified border properties");
        return new TextBorder(frame ? ReportLineStyle.None : (ReportLineStyle)top,
            frame ? ReportLineStyle.None : (ReportLineStyle)bottom, frame, shadow == 1,
            background == -1 ? null : ToRgb(background), hasVisibleBorder && color != 0 ? ToRgb(color) : null);
    }

    private readonly record struct PrintFont(string Name, double Size, bool Bold, bool Underline, bool Italic, int Color,
        CrystalPrintCondition? ColorCondition);

    private readonly Dictionary<(int Slot, CrystalSavedFieldType? Type), CrystalPrintCondition> _fieldConditions = [];

    private PrintFont ReadFont(CrystalRecordReader records, CrystalSavedFieldType? conditionalField = null, bool allowImpactTitle = false,
        bool allowCalibriDetail = false, bool allowLogicalSummaryFont = false) {
        var wrapper = records.ReadRecord(0x0101, Schema);
        var color = wrapper.ReadRecord(0x0100, Schema);
        int colorRef = color.ReadSignedInt32();
        int prefix = (int)((uint)colorRef >> 24);
        Require(prefix is 0 or 0xff && color.Remaining == 0, "Text color");
        var condition = conditionalField.HasValue ? ReadPrintProperty(wrapper, CrystalPrintProperty.FontColor, conditionalField) : null;
        ReadUnsetReferences(wrapper, conditionalField.HasValue ? 5 : 6);
        Require(wrapper.Remaining == 0, "Extra conditional font properties");
        var font = records.ReadRecord(0x0008, Schema);
        string name = ReadString(font);
        if (allowLogicalSummaryFont && name == "MS Shell Dlg") {
            Require(font.Matches([0, 0, 1, 0, 10, 0, 0, 0, 0, 0, 0, 1, 144, 0, 0, 0, 200]),
                "Logical summary font attributes");
            Require(records.ReadRecord(0x0102, Schema).Remaining == 0, "Logical summary font boundary");
            return new PrintFont(name, 10, false, false, false, ToRgb(colorRef & 0x00ffffff), condition);
        }
        Require(name is "Arial" or "Helvetica" or "Verdana" or "Tahoma" || (allowImpactTitle && name == "Impact")
            || (allowCalibriDetail && name == "Calibri"),
            "Standard sans-serif font substitution");
        for (int i = 0; i < 3; i++) font.ReadNarrow();
        font.Skip(2); // The twip size retains the fractional part of the size in points.
        int italic = font.ReadUInt16();
        int underline = font.ReadUInt16();
        Require(underline is 0 or 1 && font.ReadUInt16() == 0, "Unqualified text decoration");
        int weight = font.ReadUInt16();
        int size = font.ReadInt32();
        Require(weight is 400 or 700 && size > 0 && italic is 0 or 1 && font.Remaining == 0, "Font weight or size");
        records.ReadRecord(0x0102, Schema);
        return new PrintFont(name, Points(size), weight == 700, underline == 1, italic == 1, ToRgb(colorRef & 0x00ffffff), condition);
    }

    private CrystalPrintCondition? ReadPrintProperty(CrystalRecordReader reader, CrystalPrintProperty property,
        CrystalSavedFieldType? fieldType = null) {
        var reference = ReadFieldReference(reader);
        if (reference == (string.Empty, 0, 0xffff)) return null;
        if (reference.Pool != 1 || !_printConditions.TryGetValue(reference.Index, out var condition)
            || reference.Name != "@" + condition.Name || condition.Property != property) {
            throw Unsupported("Unqualified conditional print property attachment.");
        }
        if (condition.IsEmpty) return null;
        if (condition.Inputs is not null) {
            if (fieldType.HasValue) return BindFieldCondition(condition, fieldType);
            // The field reference follows the object format. Resolve visibility
            // once the reader knows whether this is a field or a text object.
            if (property == CrystalPrintProperty.ObjectVisibility) return condition;
        }
        if (condition.Formula is null && condition.ToolTip is null) {
            throw Unsupported(condition.BindingError ?? "Unqualified conditional print property formula.");
        }
        return condition;
    }

    private CrystalPrintCondition BindFieldCondition(CrystalPrintCondition condition, CrystalSavedFieldType? fieldType) {
        if (condition.Inputs is not { } inputs) return condition;
        var type = fieldType switch {
            CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 => CrystalSavedFieldType.Number,
            CrystalSavedFieldType.Memo => CrystalSavedFieldType.String,
            _ => fieldType
        };
        var key = (inputs.Slot, type);
        if (_fieldConditions.TryGetValue(key, out var bound)) return bound;
        _token.ThrowIfCancellationRequested();
        try {
            bound = CrystalReportProgram.BindFieldCondition(condition, inputs, type);
        } catch (ReportException error) when (error.Code == "CRYSTAL_DATA_UNSUPPORTED") {
            string location = error.Location == "Contents" ? condition.Name : error.Location;
            throw Unsupported($"{location}. {error.Message}");
        }
        _fieldConditions.Add(key, bound);
        return bound;
    }

    internal static int ToRgb(int colorRef) => (colorRef & 0x00ff00) | ((colorRef & 0xff) << 16) | (colorRef >> 16);

    private ReportNumericHighlights ReadHighlights(CrystalRecordReader records, int count) {
        if (count > _remainingHighlightRules) {
            throw OfficeInspectionLimit.Exceeded("crystal-report-layout", nameof(_limits.MaxItems), _limits.MaxItems);
        }
        _remainingHighlightRules -= count;
        var highlights = new ReportNumericHighlight[count];
        for (int i = 0; i < count; i++) {
            _token.ThrowIfCancellationRequested();
            highlights[i] = ReadHighlightRule(records.ReadRecord(0x00bf, Schema), ReadString);
        }
        return new ReportNumericHighlights(highlights);
    }

    internal static ReportNumericHighlight ReadHighlightRule(CrystalRecordReader rule, Func<CrystalRecordReader, string> readString) {
        int comparison = rule.ReadNarrow();
        Require(comparison is 3 or 5, "Numeric highlight comparison");
        string text = readString(rule);
        // Decimal.TryParse may silently round values with too many fractional or significant digits.
        Require(text.Length <= 64 && text.IndexOf('\0') < 0 && text.Count(c => c >= '0' && c <= '9') <= 28,
            "Numeric highlight precision");
        Require(decimal.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out decimal threshold) && readString(rule) == "0.00"
            && rule.ReadNarrow() == 0, "Numeric highlight thresholds");
        int textRgb = rule.ReadInt32();
        int fill = rule.ReadInt32();
        Require(textRgb <= 0xffffff && (fill <= 0xffffff || fill == 0x02000000)
            && rule.ReadNarrow() == 0 && rule.Remaining == 0, "Numeric highlight styling");
        return new ReportNumericHighlight(comparison == 3, threshold, ToRgb(textRgb), fill <= 0xffffff ? ToRgb(fill) : null);
    }

    private readonly record struct FieldPrintFormat(string? Pattern, CultureInfo? Culture, bool GregorianDate,
        bool RequiresNonNegativeInteger, bool SuppressZero, bool AppendTwelveHourClock = false, bool ClipOverflow = false, bool InlineHtml = false,
        int BooleanStyle = 0);

    private enum EmbeddedFieldKind { None, SpecialField, Database, Calculated }

    internal static (string Format, CultureInfo? Culture) ReadCurrencyProperties(CrystalRecordReader currency,
        Func<CrystalRecordReader, string> readString) {
        var format = currency.ReadRecord(0x00f8, Schema);
        Require(format.ReadUInt16() == 0, "Unqualified currency formatting");
        int negative = format.ReadNarrow();
        Require(format.ReadUInt16() == 1 && format.ReadUInt16() == 1 && format.ReadUInt16() == 2 && format.ReadNarrow() == 9,
            "Unqualified currency formatting");
        int placement = format.ReadNarrow();
        Require(format.ReadUInt16() == 0, "One currency symbol on each page");
        int position = format.ReadNarrow();
        // Dollars precede the amount inside the brackets. Most European locales write the symbol last, after a leading minus.
        bool plain = placement == 0 && negative == 1 && position == 0;
        bool trailing = position == 3 && negative == 1 && placement is 1 or 2;
        Require(plain || trailing || negative == 3 && placement == 2 && position is 0 or 1, "Unqualified currency formatting");
        string group = readString(format);
        string point = readString(format);
        string symbol = readString(format);
        bool decimalComma = (plain || trailing) && group == "." && point == ",";
        Require((decimalComma || group == "," && point == ".") && (plain || trailing
            ? (plain || symbol.Length > 0) && symbol.Length <= 8 && symbol.IndexOf('\'') < 0 : symbol == "$"), "Unqualified currency separators or symbol");
        Require(format.ReadUInt16() == 0 && format.ReadUInt16() == 0 && format.ReadUInt16() == 0
            && readString(format) == "<Default Format>", "Unqualified currency signs or zero value");
        Require(HasDefaultNumericOptions(format, allowEmpty: true), "Additional currency formatting");
        // The stored symbol stays unused when the field is set to show none.
        if (plain) return ("#,##0.00;-#,##0.00", CultureInfo.GetCultureInfo(decimalComma ? "de-DE" : "en-US"));
        return trailing ? ($"#,##0.00'{symbol}';-#,##0.00'{symbol}'", CultureInfo.GetCultureInfo(decimalComma ? "de-DE" : "en-US"))
            : ("$#,##0.00;($#,##0.00)", null);
    }

    private FieldPrintFormat ReadFieldFormats(CrystalRecordReader records, CrystalSavedFieldType type, string? explicitFormat,
        EmbeddedFieldKind embedded = EmbeddedFieldKind.None, bool isPageNumber = false, CalendarField calendarField = CalendarField.None,
        bool allowLegacyClipping = false, bool allowHtmlHeader = false) {
        bool requiresNonNegativeInteger = false;
        bool suppressZero = false;
        bool clipOverflow = false;
        var start = records.ReadRecord(0x00ea, Schema);
        var common = records.ReadRecord(0x00f1, Schema);
        var defaultFormat = common.ReadRecord(0x00f0, Schema);
        Require(defaultFormat.ReadUInt16() == 0, "Duplicate-value suppression");
        ReadUnsetReferences(common, 1);
        bool strictEmbedded = embedded != EmbeddedFieldKind.None;
        if (strictEmbedded) {
            byte defaults = (embedded, type) is (EmbeddedFieldKind.Database, CrystalSavedFieldType.DateTime)
                or (EmbeddedFieldKind.Calculated, CrystalSavedFieldType.Number) ? (byte)0 : (byte)1;
            Require(start.Remaining == 0 && common.Remaining == 0 && defaultFormat.Matches([0, defaults]),
                "Embedded field defaults");
        }
        if (calendarField is CalendarField.DataDate or CalendarField.DataTime) {
            byte defaults = calendarField == CalendarField.DataDate ? (byte)1 : (byte)0;
            Require(start.Remaining == 0 && common.Remaining == 0 && defaultFormat.Matches([0, defaults]), "Data refresh field defaults");
        }
        var currency = records.ReadRecord(0x00f9, Schema);
        var numeric = records.ReadRecord(0x00f9, Schema);
        string? numberFormat = null;
        CultureInfo? numberCulture = null;
        if (type == CrystalSavedFieldType.Currency) {
            (numberFormat, numberCulture) = ReadCurrencyProperties(currency, ReadString);
            ReadUnsetReferences(currency, 14);
            Require(currency.Remaining == 0, "Additional currency conditions");
        } else if (explicitFormat == GroupPercentageFormat) {
            ReadGroupPercentageFormat(numeric);
            numberCulture = CultureInfo.GetCultureInfo("en-US");
        } else if (type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Int32
            || (type == CrystalSavedFieldType.Int16 && numeric.Remaining != 0)) {
            (numberFormat, numberCulture, suppressZero, clipOverflow) = ReadNumberFormat(numeric, type, isPageNumber,
                embedded == EmbeddedFieldKind.Calculated, allowLegacyClipping, out requiresNonNegativeInteger);
        }
        var boolean = records.ReadRecord(0x00ef, Schema);
        int booleanStyle = 0;
        if (type == CrystalSavedFieldType.Boolean) {
            var option = boolean.ReadRecord(0x00ee, Schema);
            booleanStyle = option.ReadNarrow();
            ReadUnsetReferences(boolean, 1);
            Require(option.Remaining == 0 && boolean.Remaining == 0, "Yes or no display options");
        }
        var date = records.ReadRecord(0x00f3, Schema);
        var time = records.ReadRecord(0x00f7, Schema);
        var dateTime = records.ReadRecord(0x00f5, Schema);
        bool gregorianDate = false;
        bool appendTwelveHourClock = false;
        if (calendarField == CalendarField.DataTime) {
            numberFormat = new CalendarReader(_isVersionFourteen, ReadString).ReadRetrievalTime(time, dateTime, out _);
        } else if (type is CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime) {
            var calendar = new CalendarReader(_isVersionFourteen, ReadString);
            (numberFormat, gregorianDate, appendTwelveHourClock) = calendar.Read(date, time, dateTime, type, out _,
                explicitFormat, database: embedded == EmbeddedFieldKind.Database, embedded: strictEmbedded,
                calendarWeek: _dataset.Execution?.Group?.Child?.IsCalendarWeek == true, refreshed: calendarField == CalendarField.DataDate);
        }
        bool inlineHtml = false;
        var stringWrapper = records.ReadRecord(0x00fb, Schema);
        if (type == CrystalSavedFieldType.String) {
            int interpretation = ReadTextInterpretation(stringWrapper, out var format);
            inlineHtml = interpretation == 2 && allowHtmlHeader && _isVersionFourteen && !_subreport && !strictEmbedded;
            Require(interpretation == 0 || inlineHtml, "Styled string fields");
            ReadUnsetReferences(stringWrapper, 7);
            Require(!(strictEmbedded || inlineHtml) || (format.Remaining == 0 && stringWrapper.Remaining == 0),
                "Additional embedded text options");
        }
        var end = records.ReadRecord(0x00eb, Schema);
        Require(!(strictEmbedded || inlineHtml || calendarField is CalendarField.DataDate or CalendarField.DataTime) || end.Remaining == 0, "Field format boundary");
        return new FieldPrintFormat(explicitFormat ?? numberFormat, numberCulture, gregorianDate, requiresNonNegativeInteger,
            suppressZero, appendTwelveHourClock, clipOverflow, inlineHtml, booleanStyle);
    }

    internal static int ReadTextInterpretation(CrystalRecordReader wrapper, out CrystalRecordReader format) {
        format = wrapper.ReadRecord(0x00fa, Schema);
        Require(format.ReadNarrow() == 1 && format.ReadInt32() == 0 && format.ReadInt32() == 0 && format.ReadInt32() == 0
            && format.ReadUInt16() == 0, "Styled string fields");
        int interpretation = format.ReadNarrow();
        Require(format.ReadNarrow() == 0 && format.ReadInt32() == 65536 && format.ReadInt32() == 0 && format.ReadNarrow() == 0,
            "Styled string fields");
        return interpretation;
    }

    private static bool HasDefaultNumericOptions(CrystalRecordReader format, bool allowEmpty = false) =>
        (allowEmpty && format.Remaining == 0) || format.Matches([0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]);

    private void ReadGroupPercentageFormat(CrystalRecordReader wrapper) {
        var format = wrapper.ReadRecord(0x00f8, Schema);
        Require(format.Consume([0, 0, 1, 0, 1, 0, 1, 0, 2, 9, 2, 0, 0, 3])
            && ReadString(format) == "," && ReadString(format) == "." && ReadString(format) == "%"
            && format.Consume(new byte[6]) && ReadString(format) == "<Default Format>"
            && HasDefaultNumericOptions(format), "Group percentage display format");
        ReadUnsetReferences(wrapper, 14);
        Require(wrapper.Remaining == 0, "Additional group percentage formatting");
    }

    private (string Format, CultureInfo? NumberCulture, bool SuppressZero, bool ClipOverflow) ReadNumberFormat(CrystalRecordReader wrapper,
        CrystalSavedFieldType type, bool isPageNumber, bool embeddedCalculated, bool allowLegacyClipping, out bool requiresNonNegativeInteger) =>
        ReadNumberProperties(wrapper, type, isPageNumber, embeddedCalculated, allowLegacyClipping,
            IsIntegerFieldGroup, _isVersionFourteen && HasNestedBands, value => ReadString(value), ReadUnsetReferences, out requiresNonNegativeInteger);

    internal static (string Format, CultureInfo? NumberCulture, bool SuppressZero, bool ClipOverflow) ReadNumberProperties(
        CrystalRecordReader wrapper, CrystalSavedFieldType type, bool isPageNumber, bool embeddedCalculated, bool allowLegacyClipping,
        bool integerFieldGroup, bool nestedBands, Func<CrystalRecordReader, string> readString,
        Action<CrystalRecordReader, int> readUnset, out bool requiresNonNegativeInteger) {
        var format = wrapper.ReadRecord(0x00f8, Schema);
        int zeroStyle = format.ReadUInt16();
        bool suppressZero = zeroStyle == 1 && type == CrystalSavedFieldType.Number && !isPageNumber;
        Require(zeroStyle == 0 || suppressZero, "Numeric zero layout");
        int negativeStyle = format.ReadNarrow();
        bool digitsOnly = negativeStyle == 0 && !isPageNumber && !suppressZero;
        requiresNonNegativeInteger = negativeStyle == 3 && !isPageNumber && type == CrystalSavedFieldType.Int32;
        bool bracketed = negativeStyle == 3 && embeddedCalculated && type == CrystalSavedFieldType.Number && !suppressZero;
        Require(!embeddedCalculated || digitsOnly || bracketed, "Embedded calculated numeric format");
        Require(negativeStyle == 1 || requiresNonNegativeInteger || digitsOnly || bracketed, "Numeric negative-value layout");
        int grouping = format.ReadUInt16();
        int leadingZero = format.ReadUInt16();
        int decimals = format.ReadUInt16();
        int rounding = format.ReadNarrow();
        bool unit = decimals == 0 && rounding == 11;
        // This profile stores empty separators, an empty zero format and no leading digit.
        // Leave the numeric scalar intact and use the run culture for the visible separators.
        bool nestedAmount = nestedBands && (grouping, decimals, rounding) == (1, 2, 9);
        if ((integerFieldGroup || nestedAmount) && type == CrystalSavedFieldType.Number && !embeddedCalculated && !isPageNumber
            && !suppressZero && negativeStyle == 1 && leadingZero == 0 && (grouping, decimals, rounding) is (0, 1, 10) or (1, 2, 9)) {
            Require(format.Consume(new byte[4]) && readString(format).Length == 0 && readString(format).Length == 0
                && readString(format).Length == 0 && format.Consume(new byte[6]) && readString(format).Length == 0
                && HasDefaultNumericOptions(format), "Group number separators or display options");
            readUnset(wrapper, 14);
            Require(wrapper.Remaining == 0, "Group number conditions");
            return (grouping == 0 ? "#.0" : "#,###.00", null, false, false);
        }
        Require(grouping is 0 or 1 && (leadingZero == 1 || (unit && (digitsOnly || (negativeStyle == 1 && type == CrystalSavedFieldType.Number
                && !suppressZero && grouping == 0)) && leadingZero == 0)),
            "Numeric grouping or leading zero");
        Require(!digitsOnly || unit, "Digits-only number formatting");
        bool integral = requiresNonNegativeInteger || bracketed;
        Require(!integral || (unit && grouping == 0), "Integral field formatting");
        Require((unit || (!isPageNumber && decimals <= 8 && rounding == 9))
            && format.ReadNarrow() == 0 && format.ReadUInt16() == 0 && format.ReadNarrow() == 0,
            "Numeric rounding or currency symbol");
        string groupSeparator = readString(format);
        string decimalSeparator = readString(format);
        bool decimalComma = groupSeparator == "." && decimalSeparator == "," && !integral;
        Require(decimalComma || (groupSeparator == "," && decimalSeparator == "."), "Numeric separators");
        string inactiveSymbol = readString(format);
        Require(!isPageNumber || inactiveSymbol.Length == 0, "Page number currency symbol");
        Require(!digitsOnly || inactiveSymbol is "" or "$", "Digits-only currency symbol");
        int clip = format.ReadUInt16();
        bool clipOverflow = clip == 1 && allowLegacyClipping;
        Require((clip == 0 || clipOverflow) && format.ReadUInt16() == 0 && format.ReadUInt16() == 0
            && readString(format) == "<Default Format>", "Clipped, signed, or custom zero values");
        readUnset(wrapper, 14);
        Require(!integral || inactiveSymbol == "$", "Integral field currency symbol");
        Require(wrapper.Remaining == 0 && HasDefaultNumericOptions(format,
            allowEmpty: !(clipOverflow || isPageNumber || integral || digitsOnly)), "Additional numeric formatting");
        // A separate negative format section controls display while the bound value remains signed.
        string pattern = (digitsOnly, bracketed, grouping) switch {
            (true, _, 1) => "#,##0;#,##0",
            (true, _, _) => "0;0",
            (_, true, _) => "0;(0)",
            _ => (grouping == 1 ? "N" : "F") + decimals.ToString(CultureInfo.InvariantCulture)
        };
        // Use the culture only for this field's display. The expression still runs in the report's culture.
        CultureInfo? numberCulture = null;
        if (grouping == 1 || decimals > 0) {
            if (decimalComma) numberCulture = CultureInfo.GetCultureInfo("de-DE");
            else if (isPageNumber || digitsOnly) numberCulture = CultureInfo.GetCultureInfo("en-US");
        }
        return (pattern, numberCulture, suppressZero, clipOverflow);
    }
}
