using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Replaces {{Marker}} placeholders in text cells on this worksheet using public properties from the supplied model.
        /// Nested properties are exposed as dotted marker names, for example {{Customer.Name}}.
        /// </summary>
        [RequiresUnreferencedCode("Object-model template binding walks runtime properties, including nested values. Use the IDictionary overload in NativeAOT applications.")]
        public int ApplyTemplate(object model, IFormatProvider? provider = null, bool throwOnMissing = false) {
            ArgumentNullException.ThrowIfNull(model);
            return ApplyTemplate(ExcelTemplateBindingHelper.Create(model), provider, throwOnMissing);
        }

        /// <summary>
        /// Replaces {{Marker}} placeholders in text cells on this worksheet using public properties from the supplied model and options.
        /// Nested properties are exposed as dotted marker names, for example {{Customer.Name}}.
        /// </summary>
        [RequiresUnreferencedCode("Object-model template binding walks runtime properties, including nested values. Use the IDictionary overload in NativeAOT applications.")]
        public int ApplyTemplate(object model, ExcelTemplateOptions options) {
            ArgumentNullException.ThrowIfNull(model);
            ArgumentNullException.ThrowIfNull(options);
            return ApplyTemplateCore(ExcelTemplateBindingHelper.Create(model), options);
        }

        /// <summary>
        /// Inspects {{Marker}} placeholders on this worksheet without modifying it.
        /// </summary>
        public ExcelTemplateInspection InspectTemplate() {
            return new ExcelTemplateInspection(GetTemplateMarkers(), hasBindingInfo: false);
        }

        /// <summary>
        /// Inspects {{Marker}} placeholders on this worksheet and reports which markers are missing from the supplied values.
        /// </summary>
        public ExcelTemplateInspection InspectTemplate(IDictionary<string, object?> values) {
            ArgumentNullException.ThrowIfNull(values);
            return new ExcelTemplateInspection(GetTemplateMarkers(ExcelTemplateBindingHelper.Create(values)), hasBindingInfo: true);
        }

        /// <summary>
        /// Inspects {{Marker}} placeholders on this worksheet and reports which markers are missing from public properties on the supplied model.
        /// </summary>
        [RequiresUnreferencedCode("Object-model template inspection walks runtime properties, including nested values. Use the IDictionary overload in NativeAOT applications.")]
        public ExcelTemplateInspection InspectTemplate(object model) {
            ArgumentNullException.ThrowIfNull(model);
            return InspectTemplate(ExcelTemplateBindingHelper.Create(model));
        }

        internal IReadOnlyList<ExcelTemplateMarkerInfo> GetTemplateMarkers(IReadOnlyDictionary<string, object?>? bindings = null) {
            return _excelDocument.ExecuteReadAfterMaterializing(() => {
                var markers = new List<ExcelTemplateMarkerInfo>();
                foreach (ExcelFormulaCell cell in EnumerateStoredFormulaCells()) {
                    if (!cell.Record!.TryGetPosition(out int row, out int column)) continue;
                    ExcelCellData value = GetFormulaValueSnapshot(row, column);
                    if (value.Value is not string text || text.IndexOf("{{", StringComparison.Ordinal) < 0) {
                        continue;
                    }

                    ExcelTemplateSyntax syntax = ExcelTemplateSyntax.Parse(text);
                    bool wholeCell = syntax.IsWholeMarker;
                    foreach (ExcelTemplateMarkerSyntax match in syntax.Markers) {
                        string name = match.Name;
                        string? format = match.Format;
                        bool? isBound = null;
                        string? boundValueKind = null;
                        string? boundValueTypeName = null;
                        if (bindings != null) {
                            isBound = bindings.TryGetValue(name, out object? boundValue);
                            if (isBound.Value) {
                                boundValueKind = DescribeTemplateBoundValueKind(boundValue);
                                boundValueTypeName = boundValue?.GetType().Name;
                            }
                        }

                        markers.Add(new ExcelTemplateMarkerInfo(Name, cell.Reference ?? string.Empty, name, format, text, wholeCell, isBound, boundValueKind, boundValueTypeName));
                    }
                }

                return markers;
            });
        }

        private static string DescribeTemplateBoundValueKind(object? value) {
            if (value == null) {
                return "null";
            }

            Type type = Nullable.GetUnderlyingType(value.GetType()) ?? value.GetType();
            if (value is ExcelTemplateImage) {
                return "image";
            }

            if (value is string || value is char || value is Guid) {
                return "text";
            }

            if (value is bool) {
                return "boolean";
            }

            if (type == typeof(DateTime) || type == typeof(DateTimeOffset)) {
                return "date/time";
            }

            if (type == typeof(TimeSpan)) {
                return "duration";
            }

            if (IsNumericTemplateValue(type)) {
                return "number";
            }

            return "object";
        }

        private static bool IsNumericTemplateValue(Type type) {
            type = Nullable.GetUnderlyingType(type) ?? type;
            return type == typeof(byte)
                || type == typeof(sbyte)
                || type == typeof(short)
                || type == typeof(ushort)
                || type == typeof(int)
                || type == typeof(uint)
                || type == typeof(long)
                || type == typeof(ulong)
                || type == typeof(float)
                || type == typeof(double)
                || type == typeof(decimal);
        }

        /// <summary>Whether a cell can hold the value only as text, which no number format changes.</summary>
        private bool WritesTemplateValueAsText(object? value) => value switch {
            DateTimeOffset => WritesDateTimeOffsetAsText,
            decimal number => !ExcelExactNumber.FitsNumberCell(number),
            long number => !ExcelExactNumber.FitsNumberCell(number),
            ulong number => !ExcelExactNumber.FitsNumberCell(number),
            _ => false
        };

        /// <summary>Whether a value that fills a whole cell is written as a number, date, time or boolean instead of text.</summary>
        private static bool IsTypedTemplateValue(object? value) => value switch {
            null => false,
            bool => true,
            // Excel has no dates before 1900 and shows no negative times.
            DateTime date => date >= CellValueExcelMinimumSupportedDate,
            DateTimeOffset date => date.UtcDateTime >= CellValueExcelMinimumSupportedDate,
            TimeSpan time => time >= TimeSpan.Zero,
#if NET6_0_OR_GREATER
            DateOnly date => date.ToDateTime(TimeOnly.MinValue) >= CellValueExcelMinimumSupportedDate,
            TimeOnly => true,
#endif
            _ => IsNumericTemplateValue(value.GetType())
        };

        /// <summary>
        /// Finds the Excel number format that shows what a .NET format string shows. Formats without a match, such as
        /// month names of a culture, keep the formatted text.
        /// </summary>
        private static bool TryGetTemplateNumberFormat(object value, string format, IFormatProvider? provider, out string? numberFormat) {
            numberFormat = null;
            if (value is bool) return true;
            if (IsNumericTemplateValue(value.GetType())) {
                if (IsSharedNumberPattern(format)) {
                    numberFormat = format;
                    return true;
                }
                char kind = char.ToUpperInvariant(format[0]);
                NumberFormatInfo culture = NumberFormatInfo.GetInstance(provider);
                int decimals = kind switch {
                    'P' => culture.PercentDecimalDigits,
                    'C' => culture.CurrencyDecimalDigits,
                    _ => culture.NumberDecimalDigits
                };
                if (format.Length > 2 || format.Length == 2 && !int.TryParse(format.Substring(1), NumberStyles.None, CultureInfo.InvariantCulture, out decimals)) return false;
                numberFormat = kind switch {
                    'N' => ExcelNumberFormats.Get(ExcelNumberPreset.Decimal, decimals),
                    'F' => decimals == 0 ? "0" : "0." + new string('0', decimals),
                    'P' => ExcelNumberFormats.Get(ExcelNumberPreset.Percent, decimals),
                    'C' => ExcelNumberFormats.Get(ExcelNumberPreset.Currency, decimals, provider as CultureInfo),
                    _ => null
                };
                return numberFormat != null;
            }

            if (value is TimeSpan || !IsSharedDatePattern(format)) return false;
            // .NET puts the separators of the culture in place of these two characters.
            DateTimeFormatInfo separators = DateTimeFormatInfo.GetInstance(provider);
            if (!IsPlainSeparator(separators.DateSeparator) || !IsPlainSeparator(separators.TimeSeparator)) return false;
            numberFormat = string.Concat(format.Select(character => character switch {
                '/' => separators.DateSeparator,
                ':' => separators.TimeSeparator,
                _ => char.ToLowerInvariant(character).ToString()
            }));
            return true;

            static bool IsPlainSeparator(string separator) =>
                separator.Length > 0 && separator.All(static character => character is '-' or '/' or ':' or '.' or ' ');
        }

        /// <summary>Whether a digit pattern such as <c>#,##0.00</c> or <c>0%</c> is valid in both .NET and Excel.</summary>
        private static bool IsSharedNumberPattern(string format) {
            string digits = format.Trim('%');
            if (format.Length - digits.Length > 1) return false;
            int point = digits.IndexOf('.');
            string whole = point < 0 ? digits : digits.Substring(0, point);
            string fraction = point < 0 ? "0" : digits.Substring(point + 1);
            return (whole.Length > 0 ? whole[0] is '0' or '#' : point == 0)
                && whole.All(static character => character is '0' or '#' or ',')
                && fraction.Length > 0 && fraction.All(static character => character is '0' or '#');
        }

        /// <summary>
        /// Whether a date pattern shows the same in .NET and Excel. Excel has one letter for months and minutes: after hours
        /// or before seconds it means minutes, anywhere else months.
        /// </summary>
        private static bool IsSharedDatePattern(string format) {
            if (format.Length < 2) return false;
            var parts = new List<string>();
            for (int index = 0; index < format.Length;) {
                char character = format[index];
                int start = index;
                while (index < format.Length && format[index] == character) index++;
                int length = index - start;
                if (character is '-' or '/' or ':' or '.' or ' ') continue;
                if (character is not ('y' or 'M' or 'd' or 'H' or 'm' or 's')) return false;
                if (character == 'y' ? length is not (2 or 4) : length > 2) return false;
                parts.Add(format.Substring(start, length));
            }
            for (int index = 0; index < parts.Count; index++) {
                if (parts[index][0] is not ('M' or 'm')) continue;
                bool isMinute = index > 0 && parts[index - 1][0] == 'H' || index + 1 < parts.Count && parts[index + 1][0] == 's';
                if (isMinute != (parts[index][0] == 'm')) return false;
            }
            return parts.Count > 0;
        }

        private static string FormatTemplateValue(object? value, string? format, ExcelTemplateOptions options) {
            if (!string.IsNullOrWhiteSpace(format)
                && options.Formatters.TryGetValue(format!.Trim(), out ExcelTemplateValueFormatter? formatter)) {
                return formatter(value, options.FormatProvider) ?? string.Empty;
            }

            if (value == null) {
                return string.Empty;
            }

            if (value is TimeSpan timeSpan && IsDurationFormatAlias(format)) {
                return FormatDurationText(timeSpan);
            }

            string? resolvedFormat = ResolveTemplateFormatAlias(format);
            if (resolvedFormat == null && value is double or float) {
                return OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, options.FormatProvider ?? CultureInfo.CurrentCulture) ?? string.Empty;
            }

            if (value is IFormattable formattable) {
                return formattable.ToString(resolvedFormat, options.FormatProvider ?? CultureInfo.CurrentCulture) ?? string.Empty;
            }

            return Convert.ToString(value, options.FormatProvider as CultureInfo ?? CultureInfo.CurrentCulture) ?? string.Empty;
        }

        private static bool IsDurationFormatAlias(string? format) {
            if (string.IsNullOrWhiteSpace(format)) {
                return false;
            }

            string trimmed = format!.Trim();
            return string.Equals(trimmed, "duration", StringComparison.OrdinalIgnoreCase)
                || string.Equals(trimmed, "durationhours", StringComparison.OrdinalIgnoreCase)
                || string.Equals(trimmed, "elapsed", StringComparison.OrdinalIgnoreCase);
        }

        private static string FormatDurationText(TimeSpan value) {
            string sign = value < TimeSpan.Zero ? "-" : string.Empty;
            value = value.Duration();
            int totalHours = (int)Math.Floor(value.TotalHours);
            return string.Format(CultureInfo.InvariantCulture, "{0}{1}:{2:00}:{3:00}", sign, totalHours, value.Minutes, value.Seconds);
        }

        private static string? ResolveTemplateFormatAlias(string? format) {
            if (string.IsNullOrWhiteSpace(format)) {
                return null;
            }

            string trimmed = format!.Trim();
            switch (trimmed.ToLowerInvariant()) {
                case "currency":
                case "money":
                    return "C";
                case "percent":
                    return "P2";
                case "integer":
                case "int":
                    return "N0";
                case "decimal":
                case "number":
                    return "N2";
                case "date":
                    return "yyyy-MM-dd";
                case "datetime":
                    return "yyyy-MM-dd HH:mm:ss";
                case "time":
                    return "HH:mm:ss";
                case "duration":
                case "durationhours":
                case "elapsed":
                    return @"hh\:mm\:ss";
                default:
                    return trimmed;
            }
        }

        private static string? ResolveTemplateNumberFormatAlias(string? format, IFormatProvider? provider) {
            if (string.IsNullOrWhiteSpace(format)) {
                return null;
            }

            string trimmed = format!.Trim();
            switch (trimmed.ToLowerInvariant()) {
                case "currency":
                case "money":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.Currency, decimals: 2, provider as CultureInfo);
                case "percent":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.Percent, decimals: 2);
                case "integer":
                case "int":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.Integer);
                case "decimal":
                case "number":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.Decimal, decimals: 2);
                case "date":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.DateShort);
                case "datetime":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.DateTime);
                case "time":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.Time);
                case "duration":
                case "durationhours":
                case "elapsed":
                    return ExcelNumberFormats.Get(ExcelNumberPreset.DurationHours);
                default:
                    return null;
            }
        }
    }
}
