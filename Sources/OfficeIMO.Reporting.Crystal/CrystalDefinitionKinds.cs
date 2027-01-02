namespace OfficeIMO.Reporting.Crystal;

/// <summary>Where a section prints.</summary>
public enum CrystalSectionKind {
    /// <summary>Once at the start of the report.</summary>
    ReportHeader,
    /// <summary>Once at the end of the report.</summary>
    ReportFooter,
    /// <summary>At the top of each page.</summary>
    PageHeader,
    /// <summary>At the bottom of each page.</summary>
    PageFooter,
    /// <summary>Once for each record.</summary>
    Detail,
    /// <summary>Before the records of a group.</summary>
    GroupHeader,
    /// <summary>After the records of a group.</summary>
    GroupFooter
}

/// <summary>The type of an object in a section.</summary>
public enum CrystalObjectKind {
    /// <summary>A database field, formula, parameter, total or special field.</summary>
    Field,
    /// <summary>Text, with or without embedded fields.</summary>
    Text,
    /// <summary>A line.</summary>
    Line,
    /// <summary>A box.</summary>
    Box,
    /// <summary>A picture.</summary>
    Picture,
    /// <summary>The place of an embedded report.</summary>
    Subreport,
    /// <summary>A chart.</summary>
    Chart,
    /// <summary>A map.</summary>
    Map,
    /// <summary>A cross-tab.</summary>
    CrossTab
}

/// <summary>What a formula controls.</summary>
public enum CrystalFormulaPurpose {
    /// <summary>The stored purpose is not recognized.</summary>
    Unknown,
    /// <summary>A calculated field.</summary>
    Calculation,
    /// <summary>Which records the report reads.</summary>
    RecordSelection,
    /// <summary>Which groups the report prints.</summary>
    GroupSelection,
    /// <summary>The order or name of a group.</summary>
    GroupOrder,
    /// <summary>A format property, such as visibility or color.</summary>
    Formatting,
    /// <summary>Which saved records the report uses.</summary>
    SavedDataSelection
}

/// <summary>The language of a formula.</summary>
public enum CrystalFormulaSyntax {
    /// <summary>The stored language is not recognized.</summary>
    Unknown,
    /// <summary>Crystal syntax.</summary>
    Crystal,
    /// <summary>Basic syntax.</summary>
    Basic
}

/// <summary>The type of a field or variable.</summary>
public enum CrystalFieldType {
    /// <summary>The stored type is not recognized.</summary>
    Unknown,
    /// <summary>A 16-bit integer.</summary>
    Int16,
    /// <summary>A 32-bit integer.</summary>
    Int32,
    /// <summary>A double-precision number.</summary>
    Number,
    /// <summary>A currency amount.</summary>
    Currency,
    /// <summary>Yes or no.</summary>
    Boolean,
    /// <summary>A date.</summary>
    Date,
    /// <summary>A time of day.</summary>
    Time,
    /// <summary>A date and time.</summary>
    DateTime,
    /// <summary>Text.</summary>
    String,
    /// <summary>Long text.</summary>
    Memo,
    /// <summary>A picture.</summary>
    Picture
}

/// <summary>The calendar period that a group covers.</summary>
public enum CrystalGroupInterval {
    /// <summary>A week.</summary>
    Week,
    /// <summary>A month.</summary>
    Month,
    /// <summary>A quarter.</summary>
    Quarter,
    /// <summary>A year.</summary>
    Year
}

/// <summary>The side of a cross-tab that a grouping key uses.</summary>
public enum CrystalGroupAxis {
    /// <summary>The key groups rows.</summary>
    Row,
    /// <summary>The key groups columns.</summary>
    Column
}

/// <summary>How a summary or running total combines its values.</summary>
public enum CrystalTotalOperation {
    /// <summary>The sum.</summary>
    Sum,
    /// <summary>The average.</summary>
    Average,
    /// <summary>The sample standard deviation.</summary>
    SampleStandardDeviation,
    /// <summary>The largest value.</summary>
    Maximum,
    /// <summary>The smallest value.</summary>
    Minimum,
    /// <summary>The number of values.</summary>
    Count,
    /// <summary>The number of different values.</summary>
    DistinctCount
}

/// <summary>How an item differs between two definitions.</summary>
public enum CrystalChangeKind {
    /// <summary>The item exists only in the second definition.</summary>
    Added,
    /// <summary>The item exists only in the first definition.</summary>
    Removed,
    /// <summary>The property differs.</summary>
    Changed,
    /// <summary>A definition is incomplete, so the comparison cannot establish equality.</summary>
    Unresolved
}

/// <summary>A variable that the report declares.</summary>
public sealed class CrystalVariable {
    internal CrystalVariable(string name, CrystalFieldType dataType, bool shared) => (Name, DataType, Shared) = (name, dataType, shared);

    /// <summary>Gets the variable name.</summary>
    public string Name { get; }

    /// <summary>Gets the declared type.</summary>
    public CrystalFieldType DataType { get; }

    /// <summary>Gets whether embedded reports share the value.</summary>
    public bool Shared { get; }
}

internal static class CrystalUnits {
    internal static OfficeLength Length(int twips) => OfficeLength.Emus(twips * 635L);
    internal static OfficeLength? Length(int? twips) => twips is int value ? Length(value) : null;
    internal static OfficeColor? Color(int? rgb) => rgb is int value
        ? OfficeColor.FromRgb((byte)(value >> 16), (byte)(value >> 8), (byte)value) : null;
}
