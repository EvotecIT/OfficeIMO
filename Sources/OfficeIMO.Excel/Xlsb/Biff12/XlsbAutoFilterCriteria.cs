namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>Maps AutoFilter criteria between SpreadsheetML values and their BIFF12 record codes.</summary>
internal static class XlsbAutoFilterCriteria {
    internal const int BrtColorFilter = 168;
    internal const int BrtIconFilter = 169;
    internal const int BrtTop10Filter = 170;
    internal const int BrtDynamicFilter = 171;
    internal const int BrtBeginCustomFilters = 172;
    internal const int BrtEndCustomFilters = 173;
    internal const int BrtCustomFilter = 174;
    internal const int BrtAFilterDateGroupItem = 175;

    /// <summary>BrtCustomFilter vts (2.4.348) for a real number.</summary>
    internal const byte NumberValue = 0x04;

    /// <summary>BrtCustomFilter vts for a string.</summary>
    internal const byte StringValue = 0x06;

    /// <summary>BrtCustomFilter vts for blank cells and for cells that hold anything.</summary>
    internal const byte BlankValue = 0x0C;
    internal const byte NonBlankValue = 0x0E;

    /// <summary>
    /// The dateGroupItem parts, which are also its ST_DateTimeGrouping values in dntChecked order (2.4.5). A group states the
    /// parts up to its grouping.
    /// </summary>
    internal static readonly string[] DateParts = { "year", "month", "day", "hour", "minute", "second" };

    // BrtCustomFilter grbitSgn 1..6 (2.4.348).
    private static readonly string[] Operators = {
        "lessThan", "equal", "lessThanOrEqual",
        "greaterThan", "notEqual", "greaterThanOrEqual"
    };

    // BrtDynamicFilter cft (2.4.362): 0..2, then 0x08..0x27 in this order.
    private static readonly string[] DynamicTypes = {
        "null", "aboveAverage", "belowAverage",
        "tomorrow", "today", "yesterday",
        "nextWeek", "thisWeek", "lastWeek",
        "nextMonth", "thisMonth", "lastMonth",
        "nextQuarter", "thisQuarter", "lastQuarter",
        "nextYear", "thisYear", "lastYear",
        "yearToDate",
        "Q1", "Q2", "Q3", "Q4",
        "M1", "M2", "M3", "M4",
        "M5", "M6", "M7", "M8",
        "M9", "M10", "M11", "M12"
    };

    // KPISets (2.5.86) 0..0x10.
    private static readonly string[] IconSets = {
        "3Arrows", "3ArrowsGray", "3Flags",
        "3TrafficLights1", "3TrafficLights2", "3Signs",
        "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray",
        "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows",
        "5ArrowsGray", "5Rating", "5Quarters"
    };

    internal static bool TryGetOperator(byte code, out string value) {
        value = "equal";
        if (code < 1 || code > Operators.Length) return false;
        value = Operators[code - 1];
        return true;
    }

    internal static byte GetOperatorCode(string value) => checked((byte)(Array.IndexOf(Operators, value) + 1));

    internal static bool TryGetDynamicType(uint code, out string value) {
        value = "null";
        long index = code <= 2 ? code : code >= 0x08 ? code - 5 : -1;
        if (index < 0 || index >= DynamicTypes.Length) return false;
        value = DynamicTypes[index];
        return true;
    }

    internal static bool TryGetDynamicCode(string value, out uint code) {
        int index = Array.IndexOf(DynamicTypes, value);
        code = index <= 2 ? (uint)Math.Max(index, 0) : checked((uint)(index + 5));
        return index >= 0;
    }

    /// <summary>Dynamic types whose BrtDynamicFilter carries a computed average (xNumValue only).</summary>
    internal static bool IsAverage(uint code) => code is 0x01 or 0x02;

    /// <summary>Dynamic types whose BrtDynamicFilter carries a computed date range (xNumValue and xNumValueMax).</summary>
    internal static bool IsDateRange(uint code) => code >= 0x08 && code <= 0x17;

    internal static bool TryGetIconSet(uint code, out string value, out int iconCount) {
        value = "3Arrows";
        iconCount = 0;
        if (code >= IconSets.Length) return false;
        value = IconSets[code];
        iconCount = code <= 7 ? 3 : code <= 12 ? 4 : 5;
        return true;
    }

    internal static bool TryGetIconSetCode(string value, out uint code, out int iconCount) {
        int index = Array.IndexOf(IconSets, value);
        code = index < 0 ? 0 : (uint)index;
        iconCount = index <= 7 ? 3 : index <= 12 ? 4 : 5;
        return index >= 0;
    }
}
