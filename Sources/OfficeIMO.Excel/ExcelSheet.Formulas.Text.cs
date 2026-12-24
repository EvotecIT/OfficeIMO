using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateTextFunction(string function, string args, out FormulaArgumentValue result) {
            result = default;
            if (IsLegacyCharacterFunction(function))
                return TryEvaluateLegacyCharacter(function, SplitFormulaArguments(args, preserveEmpty: true), out result);
            if (function is "CLEAN" or "T" or "UNICODE" or "UNICHAR" or "NUMBERVALUE")
                return TryEvaluateTextConversion(function, SplitFormulaArguments(args, preserveEmpty: true), out result);

            var tokens = SplitFormulaArguments(args);
            if (function == "FORMULATEXT") return tokens.Count == 1 && TryEvaluateFormulaText(tokens[0], out result);

            if (function == "CONCAT" || function == "CONCATENATE") {
                // Only CONCAT joins every cell of a range.
                if (function == "CONCATENATE" && t_formulaArrayMode == FormulaArrayMode.Ordinary && tokens.Any(token => YieldsArray(token))) return false;
                if (tokens.Count == 0 || !TryResolveTextArgumentValues(tokens, out var parts, out string? error)) return false;
                result = error != null ? FormulaArgumentValue.Error(error) : CombineFormulaText(parts, string.Empty);
                return true;
            }

            if (function == "TEXTJOIN") {
                if (tokens.Count < 3 || tokens.Count > 254
                    || !TryResolveFormulaBranchArgument(tokens[0], out FormulaArgumentValue delimiterValue)) return false;
                if (delimiterValue.IsError) { result = delimiterValue; return true; }
                if (!TryResolveFormulaValueArgument(tokens[1], out FormulaArgumentValue emptyPolicy)) return false;
                if (emptyPolicy.IsError) {
                    result = emptyPolicy;
                    return true;
                }
                if (!emptyPolicy.Number.HasValue
                    || !TryResolveTextArgumentValues(tokens.Skip(2), out var parts, out string? error)) return false;
                bool ignoreEmpty = Math.Abs(emptyPolicy.Number.Value) >= double.Epsilon;
                if (error != null) { result = FormulaArgumentValue.Error(error); return true; }
                if (ignoreEmpty) parts = parts.Where(part => part.Length > 0).ToList();
                result = CombineFormulaText(parts, FormulaValueToText(delimiterValue));
                return true;
            }

            if (function == "TEXT") {
                if (tokens.Count != 2
                    || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value)
                    || value.IsUnresolvedFormula) {
                    return false;
                }
                if (value.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = value;
                if (!TryResolveTextArgument(tokens[1], out string format)) return false;
                if (_formulaReferenceError.IsError) return true;
                return TryFormatTextFunctionValue(NormalizeLookupResult(value), format, out result);
            }

            if (function == "TEXTBEFORE" || function == "TEXTAFTER") {
                return TryEvaluateTextBeforeAfterFunction(function == "TEXTBEFORE", tokens, out result);
            }

            if (function == "LEFT" || function == "RIGHT") {
                if (tokens.Count < 1
                    || tokens.Count > 2
                    || !TryResolveTextArgument(tokens[0], out string text)) {
                    return false;
                }

                int count = 1;
                if (tokens.Count == 2 && !TryGetTextWholeNumberArgument(tokens[1], out count)) {
                    return false;
                }

                if (count < 0) return TryTextPositionError(tokens[0], out result);

                count = Math.Min(count, text.Length);
                result = new FormulaArgumentValue(null, function == "LEFT"
                    ? text.Substring(0, count)
                    : text.Substring(text.Length - count, count));
                return true;
            }

            if (function == "MID") {
                if (tokens.Count != 3
                    || !TryResolveTextArgument(tokens[0], out string text)
                    || !TryGetTextWholeNumberArgument(tokens[1], out int start)
                    || !TryGetTextWholeNumberArgument(tokens[2], out int count)) {
                    return false;
                }

                if (start < 1 || count < 0) return TryTextPositionError(tokens[0], out result);

                bool unicode = UseUnicodeFormulaTextPositions();
                int startIndex = OffsetFormulaTextPosition(text, 0, start - 1, unicode);
                if (startIndex >= text.Length) {
                    result = new FormulaArgumentValue(null, string.Empty);
                    return true;
                }

                int endIndex = OffsetFormulaTextPosition(text, startIndex, count, unicode);
                result = FormulaArgumentValue.FromExcelTextSlice(text.Substring(startIndex, endIndex - startIndex), !unicode);
                return true;
            }

            if (function == "LEN") {
                if (tokens.Count != 1 || !TryResolveTextArgument(tokens[0], out string text)) {
                    return false;
                }

                int length = CountFormulaTextPositions(text, text.Length, UseUnicodeFormulaTextPositions());
                result = FormulaArgumentValue.FromNumber(length);
                return true;
            }

            if (function == "TRIM") {
                if (tokens.Count != 1 || !TryResolveTextArgument(tokens[0], out string text)) {
                    return false;
                }

                result = new FormulaArgumentValue(null, string.Join(" ", text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)));
                return true;
            }

            if (function == "UPPER" || function == "LOWER" || function == "PROPER") {
                if (tokens.Count != 1 || !TryResolveTextArgument(tokens[0], out string text)) {
                    return false;
                }

                string transformed = function == "UPPER"
                    ? text.ToUpperInvariant()
                    : function == "LOWER"
                        ? text.ToLowerInvariant()
                        : ToProperCase(text);
                result = new FormulaArgumentValue(null, transformed);
                return true;
            }

            if (function == "SUBSTITUTE") {
                if (tokens.Count < 3
                    || tokens.Count > 4
                    || !TryResolveTextArgument(tokens[0], out string text)
                    || !TryResolveTextArgument(tokens[1], out string oldText)
                    || !TryResolveTextArgument(tokens[2], out string newText)) {
                    return false;
                }

                if (tokens.Count == 4) {
                    if (!TryGetTextWholeNumberArgument(tokens[3], out int occurrence)) return false;
                    if (occurrence < 1) {
                        result = FormulaArgumentValue.Error("#VALUE!");
                        return true;
                    }

                    result = new FormulaArgumentValue(null, SubstituteTextOccurrence(text, oldText, newText, occurrence));
                    return true;
                }

                result = new FormulaArgumentValue(null, oldText.Length == 0 ? text : text.Replace(oldText, newText));
                return true;
            }

            if (function == "REPLACE") return TryEvaluateReplaceText(tokens, out result);

            if (function == "FIND" || function == "SEARCH") {
                if (tokens.Count < 2
                    || tokens.Count > 3
                    || !TryResolveTextArgument(tokens[0], out string findText)
                    || !TryResolveTextArgument(tokens[1], out string withinText)) {
                    return false;
                }

                int start = 1;
                if (tokens.Count == 3) {
                    if (!TryGetLookupPositionArgument(tokens[2], out start, out FormulaArgumentValue error)) return false;
                    if (error.IsError) { result = error; return true; }
                }
                bool search = function == "SEARCH";
                bool unicode = UseUnicodeFormulaTextPositions();
                int positions = CountFormulaTextPositions(withinText, withinText.Length, unicode);
                if (start < 1 || start - 1 > positions || (search && start > positions)) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }

                StringComparison comparison = search
                    ? StringComparison.OrdinalIgnoreCase
                    : StringComparison.Ordinal;
                int startIndex = OffsetFormulaTextPosition(withinText, 0, start - 1, unicode);
                int foundIndex = search && findText.IndexOfAny(new[] { '*', '?', '~' }) >= 0
                    ? FindFormulaWildcard(findText, withinText, startIndex, unicode)
                    : withinText.IndexOf(findText, startIndex, comparison);
                if (foundIndex < 0) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }

                double position = CountFormulaTextPositions(withinText, foundIndex, unicode) + 1;
                result = new FormulaArgumentValue(position, InvariantNumberText.Get(position));
                return true;
            }

            if (function == "VALUE") return tokens.Count == 1 && TryEvaluateValueConversion(tokens[0], out result);

            if (function == "EXACT") {
                if (tokens.Count != 2
                    || !TryResolveTextArgument(tokens[0], out string left)
                    || !TryResolveTextArgument(tokens[1], out string right)) {
                    return false;
                }

                double value = string.Equals(left, right, StringComparison.Ordinal) ? 1d : 0d;
                result = new FormulaArgumentValue(value, InvariantNumberText.Get(value), isBoolean: true);
                return true;
            }

            if (function == "REPT") {
                if (tokens.Count != 2
                    || !TryResolveTextArgument(tokens[0], out string text)
                    || !TryResolveFormulaValueArgument(tokens[1], out FormulaArgumentValue repeats)) {
                    return false;
                }
                if (repeats.IsError) { result = repeats; return true; }
                if (!IsFiniteFormulaNumber(repeats)) return false;
                double count = Math.Truncate(repeats.Number!.Value);

                if (count < 0) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                if (text.Length == 0 || count == 0) {
                    result = new FormulaArgumentValue(null, string.Empty);
                    return true;
                }
                if (count > CoerceValueHelper.SharedStringCharacterLimit / text.Length) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                result = new FormulaArgumentValue(null, string.Concat(Enumerable.Repeat(text, (int)count)));
                return true;
            }

            return false;
        }

        /// <summary>The first serial after December 31, 9999.</summary>
        private double DateSerialLimit => _excelDocument.DateSystem == ExcelDateSystem.NineteenFour ? 2957004D : 2958466D;

        private static FormulaArgumentValue CombineFormulaText(IReadOnlyList<string> parts, string delimiter) {
            long length = (long)delimiter.Length * Math.Max(0, parts.Count - 1);
            foreach (string part in parts) {
                length += part.Length;
                if (length > 32767) return FormulaArgumentValue.Error("#VALUE!");
            }
            return new FormulaArgumentValue(null, string.Join(delimiter, parts));
        }

        private bool TryEvaluateTextBeforeAfterFunction(bool before, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count < 2
                || tokens.Count > 6
                || YieldsArray(tokens[1])
                || !TryResolveTextArgument(tokens[0], out string text)
                || !TryResolveTextArgument(tokens[1], out string delimiter)) {
                return false;
            }

            int instance = 1;
            if (tokens.Count >= 3 && tokens[2].Length != 0 && !TryGetTextWholeNumberArgument(tokens[2], out instance)) {
                return false;
            }

            if (instance == 0 || Math.Abs((long)instance) > Math.Max(1, text.Length)) return FailFormula("#VALUE!");

            int matchMode = 0;
            if (tokens.Count >= 4 && (!TryGetTextWholeNumberArgument(tokens[3], out matchMode) || (matchMode != 0 && matchMode != 1))) {
                return false;
            }

            bool matchEnd = false;
            if (tokens.Count >= 5) {
                if (!TryEvaluateCondition(tokens[4], out matchEnd, out FormulaArgumentValue matchEndError)) return false;
                if (matchEndError.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = matchEndError;
            }

            if (_formulaReferenceError.IsError) return true;

            StringComparison comparison = matchMode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            int index;
            if (delimiter.Length == 0) {
                // An empty delimiter is found at once, at the end the search starts from.
                index = instance > 0 ? 0 : text.Length;
            } else if (!TryFindTextDelimiterOccurrence(text, delimiter, instance, comparison, out index)) {
                if (matchEnd) {
                    result = new FormulaArgumentValue(null, before ? text : string.Empty);
                    return true;
                }

                if (tokens.Count >= 6 && tokens[5].Length != 0) {
                    if (!TryResolveTextArgument(tokens[5], out string ifNotFound)) return false;
                    result = new FormulaArgumentValue(null, ifNotFound);
                    return true;
                }

                // An empty text is both too short for the instance (#VALUE!) and without the delimiter (#N/A).
                if (text.Length == 0) return false;
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }

            string extracted = before
                ? text.Substring(0, index)
                : text.Substring(index + delimiter.Length);
            result = new FormulaArgumentValue(null, extracted);
            return true;
        }

        private static bool TryFindTextDelimiterOccurrence(string text, string delimiter, int instance, StringComparison comparison, out int index) {
            if (instance > 0) {
                int searchStart = 0;
                for (int current = 1; current <= instance; current++) {
                    index = text.IndexOf(delimiter, searchStart, comparison);
                    if (index < 0) {
                        return false;
                    }

                    if (current == instance) {
                        return true;
                    }

                    searchStart = index + delimiter.Length;
                    if (searchStart > text.Length) {
                        return false;
                    }
                }
            } else {
                if (text.Length == 0) {
                    index = -1;
                    return false;
                }

                int searchStart = text.Length - 1;
                for (int current = -1; current >= instance; current--) {
                    index = text.LastIndexOf(delimiter, searchStart, comparison);
                    if (index < 0) {
                        return false;
                    }

                    if (current == instance) {
                        return true;
                    }

                    searchStart = index - 1;
                    if (searchStart < 0) {
                        return false;
                    }
                }
            }

            index = -1;
            return false;
        }

        private static string SubstituteTextOccurrence(string text, string oldText, string newText, int occurrence) {
            if (oldText.Length == 0) {
                return text;
            }

            int startIndex = 0;
            int currentOccurrence = 0;
            while (startIndex <= text.Length) {
                int index = text.IndexOf(oldText, startIndex, StringComparison.Ordinal);
                if (index < 0) {
                    return text;
                }

                currentOccurrence++;
                if (currentOccurrence == occurrence) {
                    return text.Substring(0, index) + newText + text.Substring(index + oldText.Length);
                }

                startIndex = index + oldText.Length;
            }

            return text;
        }

        private static string ToProperCase(string text) {
            var builder = new StringBuilder(text.Length);
            bool capitalizeNext = true;
            foreach (char character in text) {
                if (char.IsLetter(character)) {
                    builder.Append(capitalizeNext
                        ? char.ToUpperInvariant(character)
                        : char.ToLowerInvariant(character));
                    capitalizeNext = false;
                    continue;
                }

                builder.Append(character);
                capitalizeNext = true;
            }

            return builder.ToString();
        }

        private bool TryEvaluateMatchValue(string function, string args, out FormulaArgumentValue result,
            FormulaArgumentValue? suppliedLookup = null, FormulaLookupSource? lookupSource = null) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            FormulaArgumentValue lookupValue = suppliedLookup.GetValueOrDefault();
            bool modern = function == "XMATCH";
            if (tokens.Count < 2
                || tokens.Count > (modern ? 4 : 3)
                || (!suppliedLookup.HasValue && !TryResolveLookupArgument(tokens[0], out lookupValue))
                || lookupValue.IsUnresolvedFormula) {
                return false;
            }

            int matchMode = modern || tokens.Count >= 3 && tokens[2].Length == 0 ? 0 : 1;
            FormulaArgumentValue matchError = default;
            if (tokens.Count >= 3 && tokens[2].Length > 0) {
                bool resolved = modern
                    ? TryGetModernLookupMode(tokens[2], search: false, out matchMode, out matchError)
                    : TryGetLookupIntegerArgument(tokens[2], out matchMode, out matchError);
                if (!resolved || (!modern && !matchError.IsError && (matchMode < -1 || matchMode > 1))) return false;
            }

            int searchMode = 1;
            FormulaArgumentValue modeError = default;
            if (modern && tokens.Count >= 4 && tokens[3].Length > 0
                && !TryGetModernLookupMode(tokens[3], search: true, out searchMode, out modeError)) return false;

            int budget = MaxResolvedFormulaRangeCells;
            FormulaLookupSource lookupValues = lookupSource!;
            if (lookupSource == null && !TryResolveLookupSource(tokens[1], ref budget, out lookupValues)) return false;
            if (_formulaReferenceError.IsError) return true;
            if (lookupValues.Columns != 1 && lookupValues.Rows != 1) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            if (!modern) lookupValue = NormalizeLookupResult(lookupValue);
            int lookupMode = !modern ? -matchMode : matchMode;
            if (!modern && matchMode == 0 && !lookupValue.Number.HasValue) lookupMode = 2;
            if (lookupValue.IsError) { result = lookupValue; return true; }
            if (matchError.IsError) { result = matchError; return true; }
            if (modeError.IsError) { result = modeError; return true; }
            if (lookupValues.Error.IsError) { result = lookupValues.Error; return true; }
            if (!TryFindLookupPosition(lookupValue, lookupValues.WithPlainValues(), lookupMode, searchMode, out int position,
                out FormulaArgumentValue searchFailure, sortedApproximate: !modern && matchMode != 0)) {
                if (searchFailure.IsUnresolvedFormula) return false;
                if (searchFailure.IsError) { result = searchFailure; return true; }
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }

            result = new FormulaArgumentValue(position, InvariantNumberText.Get(position));
            return true;
        }

        /// <summary>Formats a value for TEXT with the number-format engine displayed cells use, in invariant English.</summary>
        private bool TryFormatTextFunctionValue(FormulaArgumentValue value, string format, out FormulaArgumentValue result) {
            result = default;
            if (format.Length > 0 && !SpreadsheetNumberFormatSyntax.Parse(format).IsValid) return false;
            format = SpreadsheetNumberFormatDisplay.JoinAdjacentQuotes(format);
            double number;
            if (value.IsBoolean) {
                // A logical is text to a number format, so the text section applies to it.
                result = new FormulaArgumentValue(null, SpreadsheetNumberFormatDisplay.FormatTextValue(FormulaValueToText(value), format));
                return true;
            }
            if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text) {
                number = value.Number.Value;
            } else {
                // Text that reads as a number or date is formatted as that number, unless the format only repeats text.
                string text = FormulaValueToText(value);
                FormulaArgumentValue converted = text.Trim().Length == 0 || format == "@"
                    ? FormulaArgumentValue.Error("#VALUE!") : ConvertFormulaValue(new FormulaArgumentValue(null, text));
                if (!converted.Number.HasValue) {
                    result = new FormulaArgumentValue(null, SpreadsheetNumberFormatDisplay.FormatTextValue(text, format));
                    return true;
                }
                number = converted.Number.Value;
            }
            if (!IsFinite(number)) return false;

            string? formatted;
            if (format.Length == 0) {
                formatted = string.Empty;
            } else {
                string section = SpreadsheetNumberFormatDisplay.SelectNumberFormatSection(format,
                    number < 0 ? 1 : number == 0 ? 2 : 0, number, out _);
                bool elapsed = SpreadsheetNumberFormatDisplay.HasElapsedTimeToken(section);
                if (elapsed || !SpreadsheetNumberFormatDisplay.TryFindGeneralToken(section, out _)
                    && SpreadsheetNumberFormatDisplay.IsDateTimeSection(section)) {
                    if (number < 0 && _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred || number >= DateSerialLimit) {
                        // Excel has no date for these serials: a cell shows ##### and TEXT returns an error.
                        result = FormulaArgumentValue.Error("#VALUE!");
                        return true;
                    }
                    if (elapsed) {
                        if (!SpreadsheetNumberFormatDisplay.TryFormatElapsedValue(number, format, out formatted)) return false;
                    } else {
                        formatted = FormatWorksheetDateText(number, section, _excelDocument.DateSystem);
                    }
                } else {
                    formatted = format == "@" ? FormulaValueToText(value) : SpreadsheetNumberFormatDisplay.FormatFunctionText(number, format);
                }
            }
            if (formatted == null) return false;
            result = new FormulaArgumentValue(null, formatted);
            return true;
        }

        // A position outside the text is #VALUE!, unless the text argument is already an error.
        private bool TryTextPositionError(string textToken, out FormulaArgumentValue result) {
            if (!TryResolveFormulaArgument(textToken, out result) || result.IsUnresolvedFormula) return false;
            if (!result.IsError) result = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

    }
}
