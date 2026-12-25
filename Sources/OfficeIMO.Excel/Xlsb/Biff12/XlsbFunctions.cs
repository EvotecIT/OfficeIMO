using OfficeIMO.Excel.LegacyXls.Biff;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The functions BIFF12 stores by number (MS-XLSB 2.5.98.10 Ftab): those it shares with BIFF8, and the ones BIFF8 can only
/// call by name, such as SUMIFS and the former Analysis ToolPak functions.
/// </summary>
internal static class XlsbFunctions {
    private const ushort FirstToolPakFunction = 0x0180, LastToolPakFunction = 0x01DC;

    // The published table leaves out 0x01D4, the number between AMORLINC and ACCRINT that Excel uses for CONVERT.
    private static readonly (ushort Id, string Name, byte Minimum, byte Maximum)[] Added = {
        (0x017C, "CUBEVALUE", 1, 255), (0x017D, "CUBEMEMBER", 2, 3), (0x017E, "CUBEMEMBERPROPERTY", 3, 3), (0x017F, "CUBERANKEDMEMBER", 3, 4),
        (0x0180, "HEX2BIN", 1, 2), (0x0181, "HEX2DEC", 1, 1), (0x0182, "HEX2OCT", 1, 2), (0x0183, "DEC2BIN", 1, 2),
        (0x0184, "DEC2HEX", 1, 2), (0x0185, "DEC2OCT", 1, 2), (0x0186, "OCT2BIN", 1, 2), (0x0187, "OCT2HEX", 1, 2),
        (0x0188, "OCT2DEC", 1, 1), (0x0189, "BIN2DEC", 1, 1), (0x018A, "BIN2OCT", 1, 2), (0x018B, "BIN2HEX", 1, 2),
        (0x018C, "IMSUB", 2, 2), (0x018D, "IMDIV", 2, 2), (0x018E, "IMPOWER", 2, 2), (0x018F, "IMABS", 1, 1),
        (0x0190, "IMSQRT", 1, 1), (0x0191, "IMLN", 1, 1), (0x0192, "IMLOG2", 1, 1), (0x0193, "IMLOG10", 1, 1),
        (0x0194, "IMSIN", 1, 1), (0x0195, "IMCOS", 1, 1), (0x0196, "IMEXP", 1, 1), (0x0197, "IMARGUMENT", 1, 1),
        (0x0198, "IMCONJUGATE", 1, 1), (0x0199, "IMAGINARY", 1, 1), (0x019A, "IMREAL", 1, 1), (0x019B, "COMPLEX", 2, 3),
        (0x019C, "IMSUM", 1, 255), (0x019D, "IMPRODUCT", 1, 255), (0x019E, "SERIESSUM", 4, 4), (0x019F, "FACTDOUBLE", 1, 1),
        (0x01A0, "SQRTPI", 1, 1), (0x01A1, "QUOTIENT", 2, 2), (0x01A2, "DELTA", 1, 2), (0x01A3, "GESTEP", 1, 2),
        (0x01A4, "ISEVEN", 1, 1), (0x01A5, "ISODD", 1, 1), (0x01A6, "MROUND", 2, 2), (0x01A7, "ERF", 1, 2),
        (0x01A8, "ERFC", 1, 1), (0x01A9, "BESSELJ", 2, 2), (0x01AA, "BESSELK", 2, 2), (0x01AB, "BESSELY", 2, 2),
        (0x01AC, "BESSELI", 2, 2), (0x01AD, "XIRR", 2, 3), (0x01AE, "XNPV", 3, 3), (0x01AF, "PRICEMAT", 5, 6),
        (0x01B0, "YIELDMAT", 5, 6), (0x01B1, "INTRATE", 4, 5), (0x01B2, "RECEIVED", 4, 5), (0x01B3, "DISC", 4, 5),
        (0x01B4, "PRICEDISC", 4, 5), (0x01B5, "YIELDDISC", 4, 5), (0x01B6, "TBILLEQ", 3, 3), (0x01B7, "TBILLPRICE", 3, 3),
        (0x01B8, "TBILLYIELD", 3, 3), (0x01B9, "PRICE", 6, 7), (0x01BA, "YIELD", 6, 7), (0x01BB, "DOLLARDE", 2, 2),
        (0x01BC, "DOLLARFR", 2, 2), (0x01BD, "NOMINAL", 2, 2), (0x01BE, "EFFECT", 2, 2), (0x01BF, "CUMPRINC", 6, 6),
        (0x01C0, "CUMIPMT", 6, 6), (0x01C1, "EDATE", 2, 2), (0x01C2, "EOMONTH", 2, 2), (0x01C3, "YEARFRAC", 2, 3),
        (0x01C4, "COUPDAYBS", 3, 4), (0x01C5, "COUPDAYS", 3, 4), (0x01C6, "COUPDAYSNC", 3, 4), (0x01C7, "COUPNCD", 3, 4),
        (0x01C8, "COUPNUM", 3, 4), (0x01C9, "COUPPCD", 3, 4), (0x01CA, "DURATION", 5, 6), (0x01CB, "MDURATION", 5, 6),
        (0x01CC, "ODDLPRICE", 7, 8), (0x01CD, "ODDLYIELD", 7, 8), (0x01CE, "ODDFPRICE", 8, 9), (0x01CF, "ODDFYIELD", 8, 9),
        (0x01D0, "RANDBETWEEN", 2, 2), (0x01D1, "WEEKNUM", 1, 2), (0x01D2, "AMORDEGRC", 6, 7), (0x01D3, "AMORLINC", 6, 7),
        (0x01D4, "CONVERT", 3, 3), (0x01D5, "ACCRINT", 6, 8), (0x01D6, "ACCRINTM", 4, 5), (0x01D7, "WORKDAY", 2, 3),
        (0x01D8, "NETWORKDAYS", 2, 3), (0x01D9, "GCD", 1, 255), (0x01DA, "MULTINOMIAL", 1, 255), (0x01DB, "LCM", 1, 255),
        (0x01DC, "FVSCHEDULE", 2, 2), (0x01DD, "CUBEKPIMEMBER", 3, 4), (0x01DE, "CUBESET", 2, 5), (0x01DF, "CUBESETCOUNT", 1, 1),
        (0x01E1, "COUNTIFS", 2, 254), (0x01E2, "SUMIFS", 3, 255), (0x01E3, "AVERAGEIF", 2, 3), (0x01E4, "AVERAGEIFS", 3, 255)
    };

    // SpreadsheetML spells these without the prefix that their BIFF12 name has.
    private static readonly HashSet<string> UnprefixedFutureFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "ISO.CEILING", "NETWORKDAYS.INTL", "WORKDAY.INTL"
    };

    private const string FutureFunctionPrefix = "_xlfn.";

    private static readonly Dictionary<ushort, (ushort Id, string Name, byte Minimum, byte Maximum)> ById = Added.ToDictionary(function => function.Id);

    private static readonly Dictionary<string, (ushort Id, string Name, byte Minimum, byte Maximum)> ByName =
        Added.ToDictionary(function => function.Name, StringComparer.OrdinalIgnoreCase);

    /// <summary>Finds a function by name. Some applications write the ones BIFF8 lacks with the _xlfn. prefix.</summary>
    internal static bool TryGetFunction(string name, out ushort functionId, out bool isFixed) {
        if (!ByName.TryGetValue(WithoutPrefix(name), out var function)) return BiffFormulaFunctionMetadata.TryGetFunction(WithoutPrefix(name), out functionId, out isFixed);
        functionId = function.Id;
        isFixed = function.Minimum == function.Maximum;
        return true;
    }

    internal static bool TryGetName(ushort functionId, out string? name) {
        if (!ById.TryGetValue(functionId, out var function)) return BiffFormulaFunctionMetadata.TryGetFunctionName(functionId, out name);
        name = function.Name;
        return true;
    }

    /// <summary>Gets the name and parameter count behind a PtgFunc token.</summary>
    internal static bool TryGetFixed(ushort functionId, out string? name, out int count) {
        if (!ById.TryGetValue(functionId, out var function)) return BiffFormulaFunctionMetadata.TryGetFixedFunctionMetadata(functionId, out name, out count);
        name = function.Name;
        count = function.Minimum;
        return function.Minimum == function.Maximum;
    }

    internal static bool IsSupportedArgumentCount(ushort functionId, int count) {
        if (!ById.TryGetValue(functionId, out var function)) return BiffFormulaFunctionMetadata.IsSupportedArgumentCount(functionId, count);
        if (count < function.Minimum || count > function.Maximum) return false;
        // Criteria come in pairs with their range.
        return function.Name switch {
            "COUNTIFS" => count % 2 == 0,
            "SUMIFS" or "AVERAGEIFS" => count % 2 == 1,
            _ => true
        };
    }

    /// <summary>Whether an argument of an added function takes a range as a whole; null for the functions BIFF8 has as well.</summary>
    internal static bool? TakesReference(ushort functionId, int index) {
        if (!ById.TryGetValue(functionId, out var function)) return null;
        if (functionId is >= FirstToolPakFunction and <= LastToolPakFunction) return true;
        return function.Name switch {
            "COUNTIFS" => index % 2 == 0,
            "SUMIFS" or "AVERAGEIFS" => index == 0 || index % 2 == 1,
            "AVERAGEIF" => index != 1,
            _ => false
        };
    }

    /// <summary>Gets the name a future function has in its BrtName record.</summary>
    internal static string ToStoredName(string name) => UnprefixedFutureFunctions.Contains(name) ? FutureFunctionPrefix + name.ToUpperInvariant() : name;

    /// <summary>Gets the SpreadsheetML spelling of a future function a formula calls.</summary>
    internal static string ToSpreadsheetName(string storedName) =>
        UnprefixedFutureFunctions.Contains(WithoutPrefix(storedName)) ? WithoutPrefix(storedName) : storedName;

    private static string WithoutPrefix(string name) =>
        name.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase) ? name.Substring(FutureFunctionPrefix.Length) : name;
}
