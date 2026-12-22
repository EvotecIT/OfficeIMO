namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>
    /// The built-in functions of binary workbook formulas: the Ftab table and the parameter grammar of [MS-XLS] 2.5.198.
    /// Reading and writing share this table, so both agree on which token a function uses.
    /// </summary>
    internal static class BiffFormulaFunctionMetadata {
        /// <summary>The most parameters a BIFF8 function token takes. BIFF12 raises it to 255.</summary>
        private const int MaximumBiff8Parameters = 30;

        private static readonly Dictionary<ushort, Function> ById = Functions().ToDictionary(function => function.Id);
        private static readonly Dictionary<string, Function> ByName = ById.Values.ToDictionary(function => function.Name, StringComparer.OrdinalIgnoreCase);

        /// <summary>Gets the name and parameter count behind a PtgFunc token, which does not store the count itself.</summary>
        internal static bool TryGetFixedFunctionMetadata(ushort functionId, out string? functionName, out int parameterCount) {
            functionName = null;
            parameterCount = 0;
            if (!ById.TryGetValue(functionId, out Function function)) return false;
            if (function.IsFixed) {
                parameterCount = function.Minimum;
            } else {
                // Not valid as PtgFunc, but workbooks saved by OfficeIMO 4.0 and earlier hold these with every parameter present.
                switch (functionId) {
                    case 0x0008: case 0x0009: case 0x000c: case 0x00c1: case 0x00c2: parameterCount = 1; break;
                    case 0x000d: case 0x0024: case 0x0025: case 0x00c5: parameterCount = 2; break;
                    case 0x000e: parameterCount = 3; break;
                    default: return false;
                }
            }

            functionName = function.Name;
            return true;
        }

        /// <summary>Gets the name behind a PtgFuncVar token.</summary>
        internal static bool TryGetFunctionName(ushort functionId, out string? functionName) {
            bool found = ById.TryGetValue(functionId, out Function function);
            functionName = found ? function.Name : null;
            return found;
        }

        /// <summary>Checks a parameter count against the function's grammar.</summary>
        internal static bool IsSupportedArgumentCount(ushort functionId, int parameterCount, bool binary12 = true) =>
            ById.TryGetValue(functionId, out Function function)
            && parameterCount >= function.Minimum
            && parameterCount <= (binary12 && function.Maximum == MaximumBiff8Parameters ? byte.MaxValue : function.Maximum);

        /// <summary>Finds a function by name. A fixed function is stored as PtgFunc, any other as PtgFuncVar with its count.</summary>
        internal static bool TryGetFunction(string functionName, out ushort functionId, out bool isFixed) {
            bool found = ByName.TryGetValue(functionName, out Function function);
            functionId = function.Id;
            isFixed = function.IsFixed;
            return found;
        }

        private static Function[] Functions() => new[] {
            new Function(0x0000, "COUNT", 1, 30),
            new Function(0x0001, "IF", 2, 3),
            new Function(0x0002, "ISNA", 1, 1),
            new Function(0x0003, "ISERROR", 1, 1),
            new Function(0x0004, "SUM", 1, 30),
            new Function(0x0005, "AVERAGE", 1, 30),
            new Function(0x0006, "MIN", 1, 30),
            new Function(0x0007, "MAX", 1, 30),
            new Function(0x0008, "ROW", 0, 1),
            new Function(0x0009, "COLUMN", 0, 1),
            new Function(0x000a, "NA", 0, 0),
            new Function(0x000b, "NPV", 2, 30),
            new Function(0x000c, "STDEV", 1, 30),
            new Function(0x000d, "DOLLAR", 1, 2),
            new Function(0x000e, "FIXED", 1, 3),
            new Function(0x000f, "SIN", 1, 1),
            new Function(0x0010, "COS", 1, 1),
            new Function(0x0011, "TAN", 1, 1),
            new Function(0x0012, "ATAN", 1, 1),
            new Function(0x0013, "PI", 0, 0),
            new Function(0x0014, "SQRT", 1, 1),
            new Function(0x0015, "EXP", 1, 1),
            new Function(0x0016, "LN", 1, 1),
            new Function(0x0017, "LOG10", 1, 1),
            new Function(0x0018, "ABS", 1, 1),
            new Function(0x0019, "INT", 1, 1),
            new Function(0x001a, "SIGN", 1, 1),
            new Function(0x001b, "ROUND", 2, 2),
            new Function(0x001c, "LOOKUP", 2, 4),
            new Function(0x001d, "INDEX", 2, 4),
            new Function(0x001e, "REPT", 2, 2),
            new Function(0x001f, "MID", 3, 3),
            new Function(0x0020, "LEN", 1, 1),
            new Function(0x0021, "VALUE", 1, 1),
            new Function(0x0022, "TRUE", 0, 0),
            new Function(0x0023, "FALSE", 0, 0),
            new Function(0x0024, "AND", 1, 30),
            new Function(0x0025, "OR", 1, 30),
            new Function(0x0026, "NOT", 1, 1),
            new Function(0x0027, "MOD", 2, 2),
            new Function(0x0028, "DCOUNT", 3, 3),
            new Function(0x0029, "DSUM", 3, 3),
            new Function(0x002a, "DAVERAGE", 3, 3),
            new Function(0x002b, "DMIN", 3, 3),
            new Function(0x002c, "DMAX", 3, 3),
            new Function(0x002d, "DSTDEV", 3, 3),
            new Function(0x002e, "VAR", 1, 30),
            new Function(0x002f, "DVAR", 3, 3),
            new Function(0x0030, "TEXT", 2, 2),
            new Function(0x0031, "LINEST", 1, 4),
            new Function(0x0032, "TREND", 1, 5),
            new Function(0x0033, "LOGEST", 1, 4),
            new Function(0x0034, "GROWTH", 1, 5),
            new Function(0x0038, "PV", 3, 5),
            new Function(0x0039, "FV", 3, 5),
            new Function(0x003a, "NPER", 3, 5),
            new Function(0x003b, "PMT", 3, 5),
            new Function(0x003c, "RATE", 3, 6),
            new Function(0x003d, "MIRR", 3, 3),
            new Function(0x003e, "IRR", 1, 2),
            new Function(0x003f, "RAND", 0, 0),
            new Function(0x0040, "MATCH", 2, 4),
            new Function(0x0041, "DATE", 3, 3),
            new Function(0x0042, "TIME", 3, 3),
            new Function(0x0043, "DAY", 1, 1),
            new Function(0x0044, "MONTH", 1, 1),
            new Function(0x0045, "YEAR", 1, 1),
            new Function(0x0046, "WEEKDAY", 1, 2),
            new Function(0x0047, "HOUR", 1, 1),
            new Function(0x0048, "MINUTE", 1, 1),
            new Function(0x0049, "SECOND", 1, 1),
            new Function(0x004a, "NOW", 0, 0),
            new Function(0x004b, "AREAS", 1, 1),
            new Function(0x004c, "ROWS", 1, 1),
            new Function(0x004d, "COLUMNS", 1, 1),
            new Function(0x004e, "OFFSET", 3, 5),
            new Function(0x004f, "ABSREF", 2, 2),
            new Function(0x0050, "RELREF", 2, 2),
            new Function(0x0051, "ARGUMENT", 0, 3),
            new Function(0x0052, "SEARCH", 2, 3),
            new Function(0x0053, "TRANSPOSE", 1, 1),
            new Function(0x0056, "TYPE", 1, 1),
            new Function(0x0059, "CALLER", 0, 0),
            new Function(0x005a, "DEREF", 1, 1),
            new Function(0x005b, "WINDOWS", 0, 2),
            new Function(0x005d, "DOCUMENTS", 0, 2),
            new Function(0x005e, "ACTIVE.CELL", 0, 0),
            new Function(0x005f, "SELECTION", 0, 0),
            new Function(0x0060, "RESULT", 0, 1),
            new Function(0x0061, "ATAN2", 2, 2),
            new Function(0x0062, "ASIN", 1, 1),
            new Function(0x0063, "ACOS", 1, 1),
            new Function(0x0064, "CHOOSE", 2, 30),
            new Function(0x0065, "HLOOKUP", 3, 4),
            new Function(0x0066, "VLOOKUP", 3, 4),
            new Function(0x0067, "LINKS", 0, 2),
            new Function(0x0069, "ISREF", 1, 1),
            new Function(0x006a, "GET.FORMULA", 1, 1),
            new Function(0x006b, "GET.NAME", 1, 2),
            new Function(0x006d, "LOG", 1, 2),
            new Function(0x006f, "CHAR", 1, 1),
            new Function(0x0070, "LOWER", 1, 1),
            new Function(0x0071, "UPPER", 1, 1),
            new Function(0x0072, "PROPER", 1, 1),
            new Function(0x0073, "LEFT", 1, 2),
            new Function(0x0074, "RIGHT", 1, 2),
            new Function(0x0075, "EXACT", 2, 2),
            new Function(0x0076, "TRIM", 1, 1),
            new Function(0x0077, "REPLACE", 4, 4),
            new Function(0x0078, "SUBSTITUTE", 3, 4),
            new Function(0x0079, "CODE", 1, 1),
            new Function(0x007a, "NAMES", 0, 3),
            new Function(0x007b, "DIRECTORY", 0, 1),
            new Function(0x007c, "FIND", 2, 3),
            new Function(0x007d, "CELL", 1, 2),
            new Function(0x007e, "ISERR", 1, 1),
            new Function(0x007f, "ISTEXT", 1, 1),
            new Function(0x0080, "ISNUMBER", 1, 1),
            new Function(0x0081, "ISBLANK", 1, 1),
            new Function(0x0082, "T", 1, 1),
            new Function(0x0083, "N", 1, 1),
            new Function(0x008c, "DATEVALUE", 1, 1),
            new Function(0x008d, "TIMEVALUE", 1, 1),
            new Function(0x008e, "SLN", 3, 3),
            new Function(0x008f, "SYD", 4, 4),
            new Function(0x0090, "DDB", 4, 5),
            new Function(0x0091, "GET.DEF", 1, 3),
            new Function(0x0092, "REFTEXT", 1, 2),
            new Function(0x0093, "TEXTREF", 1, 2),
            new Function(0x0094, "INDIRECT", 1, 2),
            new Function(0x00a0, "GET.CHART.ITEM", 1, 3),
            new Function(0x00a2, "CLEAN", 1, 1),
            new Function(0x00a3, "MDETERM", 1, 1),
            new Function(0x00a4, "MINVERSE", 1, 1),
            new Function(0x00a5, "MMULT", 2, 2),
            new Function(0x00a6, "FILES", 0, 2),
            new Function(0x00a7, "IPMT", 4, 6),
            new Function(0x00a8, "PPMT", 4, 6),
            new Function(0x00a9, "COUNTA", 1, 30),
            new Function(0x00b6, "GET.BAR", 0, 4),
            new Function(0x00b7, "PRODUCT", 1, 30),
            new Function(0x00b8, "FACT", 1, 1),
            new Function(0x00b9, "GET.CELL", 1, 2),
            new Function(0x00ba, "GET.WORKSPACE", 1, 1),
            new Function(0x00bb, "GET.WINDOW", 1, 2),
            new Function(0x00bc, "GET.DOCUMENT", 1, 2),
            new Function(0x00bd, "DPRODUCT", 3, 3),
            new Function(0x00be, "ISNONTEXT", 1, 1),
            new Function(0x00bf, "GET.NOTE", 0, 3),
            new Function(0x00c1, "STDEVP", 1, 30),
            new Function(0x00c2, "VARP", 1, 30),
            new Function(0x00c3, "DSTDEVP", 3, 3),
            new Function(0x00c4, "DVARP", 3, 3),
            new Function(0x00c5, "TRUNC", 1, 2),
            new Function(0x00c6, "ISLOGICAL", 1, 1),
            new Function(0x00c7, "DCOUNTA", 3, 3),
            new Function(0x00cc, "USDOLLAR", 1, 2),
            new Function(0x00cd, "FINDB", 2, 3),
            new Function(0x00ce, "SEARCHB", 2, 3),
            new Function(0x00cf, "REPLACEB", 4, 4),
            new Function(0x00d0, "LEFTB", 1, 2),
            new Function(0x00d1, "RIGHTB", 1, 2),
            new Function(0x00d2, "MIDB", 3, 3),
            new Function(0x00d3, "LENB", 1, 1),
            new Function(0x00d4, "ROUNDUP", 2, 2),
            new Function(0x00d5, "ROUNDDOWN", 2, 2),
            new Function(0x00d6, "ASC", 1, 1),
            new Function(0x00d7, "DBCS", 1, 1),
            new Function(0x00d8, "RANK", 2, 3),
            new Function(0x00db, "ADDRESS", 2, 5),
            new Function(0x00dc, "DAYS360", 2, 3),
            new Function(0x00dd, "TODAY", 0, 0),
            new Function(0x00de, "VDB", 5, 7),
            new Function(0x00e3, "MEDIAN", 1, 30),
            new Function(0x00e4, "SUMPRODUCT", 1, 30),
            new Function(0x00e5, "SINH", 1, 1),
            new Function(0x00e6, "COSH", 1, 1),
            new Function(0x00e7, "TANH", 1, 1),
            new Function(0x00e8, "ASINH", 1, 1),
            new Function(0x00e9, "ACOSH", 1, 1),
            new Function(0x00ea, "ATANH", 1, 1),
            new Function(0x00eb, "DGET", 3, 3),
            new Function(0x00f2, "GET.LINK.INFO", 2, 4),
            new Function(0x00f3, "TEXT.BOX", 1, 4),
            new Function(0x00f4, "INFO", 1, 1),
            new Function(0x00f6, "GET.OBJECT", 1, 5),
            new Function(0x00f7, "DB", 4, 5),
            new Function(0x00fc, "FREQUENCY", 2, 2),
            new Function(0x0101, "EVALUATE", 1, 1),
            new Function(0x0102, "GET.TOOLBAR", 1, 2),
            new Function(0x0103, "GET.TOOL", 1, 3),
            new Function(0x0105, "ERROR.TYPE", 1, 1),
            new Function(0x010c, "GET.WORKBOOK", 1, 2),
            new Function(0x010d, "AVEDEV", 1, 30),
            new Function(0x010e, "BETADIST", 3, 5),
            new Function(0x010f, "GAMMALN", 1, 1),
            new Function(0x0110, "BETAINV", 3, 5),
            new Function(0x0111, "BINOMDIST", 4, 4),
            new Function(0x0112, "CHIDIST", 2, 2),
            new Function(0x0113, "CHIINV", 2, 2),
            new Function(0x0114, "COMBIN", 2, 2),
            new Function(0x0115, "CONFIDENCE", 3, 3),
            new Function(0x0116, "CRITBINOM", 3, 3),
            new Function(0x0117, "EVEN", 1, 1),
            new Function(0x0118, "EXPONDIST", 3, 3),
            new Function(0x0119, "FDIST", 3, 3),
            new Function(0x011a, "FINV", 3, 3),
            new Function(0x011b, "FISHER", 1, 1),
            new Function(0x011c, "FISHERINV", 1, 1),
            new Function(0x011d, "FLOOR", 2, 2),
            new Function(0x011e, "GAMMADIST", 4, 4),
            new Function(0x011f, "GAMMAINV", 3, 3),
            new Function(0x0120, "CEILING", 2, 2),
            new Function(0x0121, "HYPGEOMDIST", 4, 4),
            new Function(0x0122, "LOGNORMDIST", 3, 3),
            new Function(0x0123, "LOGINV", 3, 3),
            new Function(0x0124, "NEGBINOMDIST", 3, 3),
            new Function(0x0125, "NORMDIST", 4, 4),
            new Function(0x0126, "NORMSDIST", 1, 1),
            new Function(0x0127, "NORMINV", 3, 3),
            new Function(0x0128, "NORMSINV", 1, 1),
            new Function(0x0129, "STANDARDIZE", 3, 3),
            new Function(0x012a, "ODD", 1, 1),
            new Function(0x012b, "PERMUT", 2, 2),
            new Function(0x012c, "POISSON", 3, 3),
            new Function(0x012d, "TDIST", 3, 3),
            new Function(0x012e, "WEIBULL", 4, 4),
            new Function(0x012f, "SUMXMY2", 2, 2),
            new Function(0x0130, "SUMX2MY2", 2, 2),
            new Function(0x0131, "SUMX2PY2", 2, 2),
            new Function(0x0132, "CHITEST", 2, 2),
            new Function(0x0133, "CORREL", 2, 2),
            new Function(0x0134, "COVAR", 2, 2),
            new Function(0x0135, "FORECAST", 3, 3),
            new Function(0x0136, "FTEST", 2, 2),
            new Function(0x0137, "INTERCEPT", 2, 2),
            new Function(0x0138, "PEARSON", 2, 2),
            new Function(0x0139, "RSQ", 2, 2),
            new Function(0x013a, "STEYX", 2, 2),
            new Function(0x013b, "SLOPE", 2, 2),
            new Function(0x013c, "TTEST", 4, 4),
            new Function(0x013d, "PROB", 3, 4),
            new Function(0x013e, "DEVSQ", 1, 30),
            new Function(0x013f, "GEOMEAN", 1, 30),
            new Function(0x0140, "HARMEAN", 1, 30),
            new Function(0x0141, "SUMSQ", 1, 30),
            new Function(0x0142, "KURT", 1, 30),
            new Function(0x0143, "SKEW", 1, 30),
            new Function(0x0144, "ZTEST", 2, 3),
            new Function(0x0145, "LARGE", 2, 2),
            new Function(0x0146, "SMALL", 2, 2),
            new Function(0x0147, "QUARTILE", 2, 2),
            new Function(0x0148, "PERCENTILE", 2, 2),
            new Function(0x0149, "PERCENTRANK", 2, 3),
            new Function(0x014a, "MODE", 1, 30),
            new Function(0x014b, "TRIMMEAN", 2, 2),
            new Function(0x014c, "TINV", 2, 2),
            new Function(0x0150, "CONCATENATE", 1, 30),
            new Function(0x0151, "POWER", 2, 2),
            new Function(0x0156, "RADIANS", 1, 1),
            new Function(0x0157, "DEGREES", 1, 1),
            new Function(0x0158, "SUBTOTAL", 2, 254), // Excel 2007 and later store up to 254.
            new Function(0x0159, "SUMIF", 2, 3),
            new Function(0x015a, "COUNTIF", 2, 2),
            new Function(0x015b, "COUNTBLANK", 1, 1),
            new Function(0x015c, "SCENARIO.GET", 1, 2),
            new Function(0x015d, "OPTIONS.LISTS.GET", 1, 1),
            new Function(0x015e, "ISPMT", 4, 4),
            new Function(0x015f, "DATEDIF", 3, 3),
            new Function(0x0160, "DATESTRING", 1, 1),
            new Function(0x0161, "NUMBERSTRING", 2, 2),
            new Function(0x0162, "ROMAN", 1, 2),
            new Function(0x0163, "OPEN.DIALOG", 0, 4),
            new Function(0x0164, "SAVE.DIALOG", 0, 5),
            new Function(0x0165, "VIEW.GET", 1, 2),
            new Function(0x0166, "GETPIVOTDATA", 2, 30),
            new Function(0x0167, "HYPERLINK", 1, 2),
            new Function(0x0168, "PHONETIC", 1, 1),
            new Function(0x0169, "AVERAGEA", 1, 30),
            new Function(0x016a, "MAXA", 1, 30),
            new Function(0x016b, "MINA", 1, 30),
            new Function(0x016c, "STDEVPA", 1, 30),
            new Function(0x016d, "VARPA", 1, 30),
            new Function(0x016e, "STDEVA", 1, 30),
            new Function(0x016f, "VARA", 1, 30),
            new Function(0x0170, "BAHTTEXT", 1, 1),
            new Function(0x0171, "THAIDAYOFWEEK", 1, 1),
            new Function(0x0172, "THAIDIGIT", 1, 1),
            new Function(0x0173, "THAIMONTHOFYEAR", 1, 1),
            new Function(0x0174, "THAINUMSOUND", 1, 1),
            new Function(0x0175, "THAINUMSTRING", 1, 1),
            new Function(0x0176, "THAISTRINGLENGTH", 1, 1),
            new Function(0x0177, "ISTHAIDIGIT", 1, 1),
            new Function(0x0178, "ROUNDBAHTDOWN", 1, 1),
            new Function(0x0179, "ROUNDBAHTUP", 1, 1),
            new Function(0x017a, "THAIYEAR", 1, 1),
            new Function(0x017b, "RTD", 3, 30),
            new Function(0x01e0, "IFERROR", 2, 2),
        };

        private readonly struct Function {
            internal Function(ushort id, string name, byte minimum, byte maximum) {
                Id = id;
                Name = name;
                Minimum = minimum;
                Maximum = maximum;
            }

            internal ushort Id { get; }

            internal string Name { get; }

            internal byte Minimum { get; }

            internal byte Maximum { get; }

            internal bool IsFixed => Minimum == Maximum;
        }
    }
}
