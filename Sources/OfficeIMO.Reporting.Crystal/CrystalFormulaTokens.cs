using System.Text;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Tokenizes Crystal report formulas and preserves statement boundaries in Basic syntax.</summary>
internal sealed class CrystalFormulaTokens(string source, string name, bool basicSyntax = false) {
    internal enum TokenKind { End, Word, Integer, Decimal, Field, String, Calendar, Symbol, Separator }
    internal readonly record struct Token(TokenKind Kind, string Text, int Offset);

    private const int MaxTokens = 2048;
    private const int MaxIdentifierCharacters = 254;
    internal const int MaximumStringCharacters = 65534;
    private static readonly HashSet<string> ReservedVariableWords = new(StringComparer.OrdinalIgnoreCase) {
        "Local", "Global", "Shared", "NumberVar", "CurrencyVar", "StringVar", "BooleanVar", "DateVar", "TimeVar", "DateTimeVar",
        "If", "Then", "Else", "Select", "In", "Range", "Redim", "Preserve", "Option", "MakeArray", "Filter", "Split", "Case", "Default", "For", "To", "Step", "Do", "While", "Until", "Repeat", "Exit",
        "And", "Or", "Not", "Xor", "Eqv", "Imp", "Like", "Mod", "True", "False",
        "Length", "Sin", "IIf", "Switch", "Chr", "ToText", "CDbl", "ToNumber", "Abs", "Truncate", "DateDiff", "Date", "DateTime", "CurrentDate", "IsNull", "Previous", "Next",
        "PreviousValue", "NextValue", "OnFirstRecord", "OnLastRecord", "PageNofM", "PrintDate", "PrintTime", "DataDate", "DataTime",
        "PreviousIsNull", "NextIsNull", "PageNumber", "TotalPageCount", "RecordNumber", "Sum", "Count", "Color",
        "BeforeReadingRecords", "WhileReadingRecords", "WhilePrintingRecords", "EvaluateAfter"
    };
    private static readonly HashSet<string> ScalarFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "ToXMLColumn", "ToXMLRow", "ToXMLData",
        "UpperCase", "UCase", "LowerCase", "LCase", "ProperCase", "Trim", "TrimLeft", "TrimRight", "LTrim", "RTrim",
        "Space", "Left", "Right", "Mid", "Replace", "InStr", "InStrRev", "Length", "Len", "AscW", "ChrW",
        "DayOfWeek", "WeekDay", "WeekdayName", "MonthName", "Day", "Month", "Year", "Hour", "Minute", "Second",
        "CurrentTime", "CurrentDateTime", "Timer", "DateAdd", "DatePart", "DateSerial", "TimeSerial", "CDate", "CDateTime", "CTime", "DateValue", "TimeValue", "DateTimeValue",
        "Time", "IsTime", "IsDate", "IsDateTime", "ReplicateString", "Choose", "CBool", "CCur", "CDbl", "ToNumber", "IsNumeric", "NumericText", "Val",
        "ExchGetId", "ExchGetPath", "ExchGetSite", "ExchGetOrganization",
        "HasValue", "GetValueDescriptions", "Rnd", "ToWords", "ShiftDateTime", "Picture", "LooksLike", "Soundex", "ExtractString", "ByteToText", "Now",
        "DateTo2000", "DateTimeTo2000", "DTSTo2000", "DTSToDate", "DTSToTimeString", "DTSToDateTime", "DTSToTimeField",
        "DTSToSeconds", "DateTimeToDate", "DateTimeToTime", "DateTimeToSeconds",
        "StrReverse", "StrCmp", "Roman", "URLEncode", "URLDecode", "CStr"
    };
    private static readonly HashSet<string> MathFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "Pi", "Sgn", "Int", "Fix", "Round", "RoundUp", "Truncate", "MRound", "Ceiling", "Floor", "Remainder",
        "Sin", "Cos", "Tan", "Atn", "Exp", "Log", "Sqr"
    };
    private static readonly HashSet<string> ArrayFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "Join", "UBound", "Sum", "Count", "DistinctCount", "Average", "Maximum", "Minimum", "Variance",
        "PopulationVariance", "StdDev", "PopulationStdDev"
    };
    private static readonly HashSet<string> RangeFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "HasLowerBound", "HasUpperBound", "GetLowerBound", "GetUpperBound", "IncludesLowerBound", "IncludesUpperBound"
    };
    private static readonly HashSet<string> FinancialFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "FRCurrentRatio", "FRQuickRatio", "FRDebtEquityRatio", "FREquityVsTotalAssets", "FRNetProfitMargin",
        "FRGrossProfitMargin", "FROperatingProfitMargin", "FRInterestCoverage", "FRCashFlowVsTotalDebt", "FRReturnOnEquity",
        "FRReturnOnNetFixedAssets", "FRReturnOnTotalAssets", "FRReturnOnInvestedCapital", "FRReturnOnCommonEquity",
        "FREarningsPerCommonShare", "FRAccRecTurnover", "FRInventoryTurnover", "FRPriceEarningsRatio", "FRDividendYield",
        "AccrInt", "CoupDayBS", "CoupDays", "CoupDaysNC", "CoupNCD", "CoupNum", "CoupPCD", "Duration", "MDuration", "Price", "Yield",
        "OddFPrice", "OddFYield", "OddLPrice", "OddLYield", "AmorDEGRC", "AmorLINC",
        "AccrIntM", "Days360", "Disc", "IntRate", "PriceDisc", "PriceMat", "Received", "TBillEq", "TBillPrice",
        "TBillYield", "YearFrac", "YieldDisc", "YieldMat",
        "CumIPMT", "CumPrinc", "DB", "DDB", "DollarDE", "DollarFR", "Effect", "FV", "FVSchedule", "IPmt", "IRR", "ISPMT",
        "MIRR", "Nominal", "NPer", "NPV", "Pmt", "PPmt", "PV", "Rate", "SLN", "SYD", "VDB", "XIRR", "XNPV"
    };
    internal static bool IsFinancialFunction(string name) => FinancialFunctions.Contains(name);
    private static readonly HashSet<string> DateRanges = new(StringComparer.OrdinalIgnoreCase) {
        "WeekToDateFromSun", "MonthToDate", "YearToDate", "Last7Days", "Last4WeeksToSun", "LastFullWeek", "LastFullMonth",
        "AllDatesToToday", "AllDatesToYesterday", "AllDatesFromToday", "AllDatesFromTomorrow",
        "Aged0To30Days", "Aged31To60Days", "Aged61To90Days", "Over90Days", "Next30Days", "Next31To60Days", "Next61To90Days", "Next91To365Days",
        "Calendar1stQtr", "Calendar2ndQtr", "Calendar3rdQtr", "Calendar4thQtr", "Calendar1stHalf", "Calendar2ndHalf", "LastYearMTD", "LastYearYTD"
    };
    internal static bool IsDateRange(string name) => DateRanges.Contains(name);
    internal static bool IsArrayFunction(string name) => ArrayFunctions.Contains(name);
    internal static bool IsRangeFunction(string name) => RangeFunctions.Contains(name);
    internal static bool IsMathFunction(string name) => MathFunctions.Contains(name);
    internal static bool IsScalarFunction(string name) =>
        ScalarFunctions.Contains(name) || IsFinancialFunction(name) || IsMathFunction(name) || IsRangeFunction(name) || IsArrayFunction(name);

    private int _position;
    private int _count;
    private bool _statementStart = true;

    internal Token Read() {
        SkipTrivia();
        int start = _position;
        if (start == source.Length) return new Token(TokenKind.End, string.Empty, start);
        if (++_count > MaxTokens) throw Unsupported(start, "The formula exceeds the token limit.");
        char ch = source[_position++];
        if (basicSyntax && ch is '\r' or '\n' or ':') {
            if (ch == '\r' && _position < source.Length && source[_position] == '\n') _position++;
            _statementStart = true;
            return new Token(TokenKind.Separator, ch == ':' ? ":" : "\n", start);
        }
        _statementStart = false;
        if (char.IsLetter(ch) || ch == '_') {
            while (_position < source.Length && (char.IsLetterOrDigit(source[_position]) || source[_position] == '_')) {
                _position++;
            }
            if (_position - start > MaxIdentifierCharacters) throw Unsupported(start, "The identifier exceeds the Crystal length limit.");
            return FromSource(TokenKind.Word, start);
        }
        if (IsDigit(ch) || (ch == '.' && AtDigit())) return ReadNumber(ch, start);
        if (ch == '"' || (!basicSyntax && ch == '\'')) return ReadStringLiteral(ch, start);
        if (ch == '#') {
            int finish = source.IndexOf('#', _position);
            if (finish < 0 || finish - _position > 256)
                throw Unsupported(start, "The calendar literal is incomplete or too long.");
            string literal = source.Substring(_position, finish - _position);
            if (literal.IndexOfAny(['\r', '\n']) >= 0) throw Unsupported(start, "The calendar literal crosses a line break.");
            _position = finish + 1;
            return new Token(TokenKind.Calendar, literal, start);
        }
        if (ch == '{') {
            int finish = source.IndexOf('}', _position);
            if (finish < 0) throw Unsupported(start, "A field reference is incomplete.");
            if (finish - _position > MaximumStringCharacters) throw Unsupported(start, "The operand exceeds the Crystal length limit.");
            string value = source.Substring(_position, finish - _position);
            _position = finish + 1;
            return new Token(TokenKind.Field, value, start);
        }
        if (!basicSyntax && ch == ':' && _position < source.Length && source[_position] == '=') {
            _position++;
            return FromSource(TokenKind.Symbol, start);
        }
        if (_position < source.Length && ((ch == '<' && source[_position] is ('>' or '='))
            || (ch == '>' && source[_position] == '='))) {
            _position++;
            return FromSource(TokenKind.Symbol, start);
        }
        if (ch is '(' or ')' or '[' or ']' or ';' or ',' or '+' or '-' or '*' or '/' or '^' or '\\' or '&' or '=' or '<' or '>' || (!basicSyntax && ch is '$' or ':' or '%')) {
            return FromSource(TokenKind.Symbol, start);
        }
        throw Unsupported(start, "The formula contains an unsupported token.");
    }

    internal ReportException Unsupported(int offset, string message) =>
        new("CRYSTAL_DATA_UNSUPPORTED", $"{name} at character {offset + 1}", message);

    internal static bool IsPrintFunction(string word) => word.ToUpperInvariant() is
        "DRILLDOWNGROUPLEVEL" or "RECORDSELECTION" or "GROUPSELECTION" or "CONTENTLOCALE" or "PRINTTIMEZONE"
        or "FILENAME" or "SELECTIONLOCALE" or "CURRENTCEUSERNAME" or "CURRENTCEUSERID" or "CURRENTCEUSERTIMEZONE"
        or "DATATIMEZONE" or "CURRENTPAGEORIENTATION" or "CRPORTRAIT" or "CRLANDSCAPE"
        or "INREPEATEDGROUPHEADER" or "GROUPNUMBER" or "GROUPINGLEVEL" or "COUNTHIERARCHICALCHILDREN" or "HIERARCHYLEVEL";

    internal static string? DocumentProperty(string word) => word.ToUpperInvariant() switch {
        "REPORTTITLE" => "Report Title",
        "REPORTCOMMENTS" => "Report Comments",
        "FILEAUTHOR" => "File Author",
        "FILECREATIONDATE" => "File Creation Date",
        "MODIFICATIONDATE" => "Modification Date",
        "MODIFICATIONTIME" => "Modification Time",
        _ => null
    };

    internal static bool IsReservedVariableWord(string value) =>
        ReservedVariableWords.Contains(value) || IsDateRange(value) || IsScalarFunction(value) || IsPrintFunction(value) || DocumentProperty(value) is not null
        || value.Equals("Split", StringComparison.OrdinalIgnoreCase) || value.Equals("Array", StringComparison.OrdinalIgnoreCase);

    private Token ReadNumber(char first, int start) {
        while (AtDigit()) _position++;
        if (first == '.') return FromSource(TokenKind.Decimal, start);
        if (_position < source.Length && source[_position] == '.') {
            _position++;
            while (AtDigit()) _position++;
            return FromSource(TokenKind.Decimal, start);
        }
        return FromSource(TokenKind.Integer, start);
    }

    private bool AtDigit() => _position < source.Length && IsDigit(source[_position]);

    private static bool IsDigit(char value) => value is >= '0' and <= '9';

    private Token ReadStringLiteral(char delimiter, int start) {
        StringBuilder? value = null;
        int segmentStart = _position;
        while (_position < source.Length) {
            char character = source[_position++];
            if (character is '\r' or '\n') throw Unsupported(start, "A string literal crosses a line break.");
            if (character != delimiter) continue;
            bool doubled = _position < source.Length && source[_position] == delimiter;
            int segmentLength = _position - segmentStart - (doubled ? 0 : 1);
            if ((value?.Length ?? 0) + segmentLength > MaximumStringCharacters) {
                throw Unsupported(start, "The operand exceeds the Crystal length limit.");
            }
            if (!doubled) {
                string text = value is null ? source.Substring(segmentStart, segmentLength)
                    : value.Append(source, segmentStart, segmentLength).ToString();
                return new Token(TokenKind.String, text, start);
            }
            value ??= new StringBuilder();
            value.Append(source, segmentStart, segmentLength);
            segmentStart = ++_position;
        }
        throw Unsupported(start, "A string literal is incomplete.");
    }

    private Token FromSource(TokenKind kind, int start) => new(kind, source.Substring(start, _position - start), start);

    private void SkipTrivia() {
        while (_position < source.Length) {
            char current = source[_position];
            if (char.IsWhiteSpace(current) && (!basicSyntax || current is not ('\r' or '\n'))) {
                _position++;
            } else if (basicSyntax && (current == '\'' || (_statementStart && StartsBasicRem()))) {
                while (_position < source.Length && source[_position] is not ('\r' or '\n')) _position++;
            } else if (basicSyntax && current == '_' && ConsumeBasicContinuation()) {
                continue;
            } else if (!basicSyntax && current == '/' && _position + 1 < source.Length && source[_position + 1] == '/') {
                _position += 2;
                while (_position < source.Length && source[_position] is not ('\r' or '\n')) _position++;
            } else {
                break;
            }
        }
    }

    private bool StartsBasicRem() => source.Length - _position >= 3
        && string.Compare(source, _position, "Rem", 0, 3, StringComparison.OrdinalIgnoreCase) == 0
        && (_position + 3 == source.Length || char.IsWhiteSpace(source[_position + 3]));

    private bool ConsumeBasicContinuation() {
        if (_position == 0 || source[_position - 1] is not (' ' or '\t')) return false;
        int next = _position + 1;
        while (next < source.Length && source[next] is ' ' or '\t') next++;
        if (next == source.Length || source[next] is not ('\r' or '\n')) return false;
        if (source[next++] == '\r' && next < source.Length && source[next] == '\n') next++;
        _position = next;
        return true;
    }
}
