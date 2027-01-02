using System.Data;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>An inert snapshot of one report. Reading a definition never runs a formula, command or data connection.</summary>
/// <remarks>Names, text, expressions and optional saved rows are untrusted and may contain private data.
/// Check <see cref="Findings"/> before relying on an empty list. Execution and print support are separate.</remarks>
public sealed partial class CrystalReportDefinition {
    internal CrystalReportDefinition() { }

    /// <summary>The name stored in the report header, when present.</summary>
    public string? Name { get; internal init; }

    /// <summary>Authored document properties, when the summary information is available.</summary>
    public CrystalReportProperties? Properties { get; internal init; }

    /// <summary>Whether the reader accounted for the definition, including every referenced child and requested snapshot.</summary>
    public bool IsComplete => Findings.Count == 0;

    /// <summary>Missing or unrecognized content, with locations relative to the original compound document.</summary>
    public IReadOnlyList<OfficeDiagnostic> Findings { get; internal init; } = [];

    /// <summary>Authored paper dimensions and margins. Printer defaults remain unspecified.</summary>
    public CrystalPageSetup PageSetup { get; internal init; } = new();

    /// <summary>All authored sections in source order, including suppressed sections.</summary>
    public IReadOnlyList<CrystalSection> Sections { get; internal init; } = [];

    /// <summary>Objects declared outside a section, including data-only chart definitions.</summary>
    public IReadOnlyList<CrystalReportObject> UnplacedObjects { get; internal init; } = [];

    /// <summary>Database fields in declaration order. The stored type distinguishes dates from timestamps and numbers from currency.</summary>
    public IReadOnlyList<CrystalField> Fields { get; internal init; } = [];

    /// <summary>Parameter declarations and choices, without captured answers.</summary>
    public IReadOnlyList<ReportParameter> Parameters { get; internal init; } = [];

    /// <summary>Nonempty formula sources, including selection and formatting formulas.</summary>
    public IReadOnlyList<CrystalFormula> Formulas { get; internal init; } = [];

    /// <summary>Report variables in the variable directory, including those shared with a subreport.</summary>
    public IReadOnlyList<CrystalVariable> Variables { get; internal init; } = [];

    /// <summary>SQL expression fields as written, without evaluating them or contacting a database.</summary>
    public IReadOnlyList<(string Name, string Expression)> SqlExpressions { get; internal init; } = [];

    internal IReadOnlyList<(int Expression, string Name, int? FieldIndex)> SqlOperands { get; init; } = [];

    /// <summary>Row count declared in this scope's saved directory, zero for an empty directory or null when unavailable.</summary>
    /// <remarks>The count does not verify that the stored rows are readable.</remarks>
    public int? DeclaredSavedRows { get; internal init; }

    /// <summary>Qualified names in saved column order and their zero-based declaration indices in <see cref="Fields"/>.</summary>
    /// <remarks>Table aliases in these names do not establish physical database locations.</remarks>
    public IReadOnlyList<(int FieldIndex, string Name)> SavedFields { get; internal init; } = [];

    /// <summary>Grouping keys from outermost to innermost. Chart and cross-tab groups stay with their objects.</summary>
    public IReadOnlyList<CrystalOrder> Groups { get; internal init; } = [];

    /// <summary>Explicit sort keys in priority order.</summary>
    public IReadOnlyList<CrystalOrder> Sorts { get; internal init; } = [];

    /// <summary>Report and group summaries.</summary>
    public IReadOnlyList<CrystalTotal> Summaries { get; internal init; } = [];

    /// <summary>Totals evaluated while reading or printing the report.</summary>
    public IReadOnlyList<CrystalTotal> RunningTotals { get; internal init; } = [];

    /// <summary>Subreport placements and their parameter links. Repeated placements share a child definition.</summary>
    public IReadOnlyList<CrystalSubreport> Subreports { get; internal init; } = [];

    /// <summary>Fingerprint of the query session, which is not interpreted. Only a comparison uses it.</summary>
    internal string? QuerySession { get; init; }
}

/// <summary>Paper rectangle and margins as stored, before printer-specific orientation and fallback rules.</summary>
public sealed class CrystalPageSetup {
    internal CrystalPageSetup() { }
    internal (int Kind, int Mode, int Paper, CrystalPaperStyle Style, int Option)? Options { get; set; }
    internal CrystalPrinterSettings? Printer { get; set; }
    internal bool? RequiresCompactA4 { get; set; }
    internal bool EmptyPrinterDirectory { get; set; }

    /// <summary>The stored printer orientation, when specified.</summary>
    public OfficePageOrientation? Orientation { get; internal set; }
    /// <summary>The paper form requested by the report. Reading it never contacts a printer.</summary>
    public string? PaperForm { get; internal set; }
    /// <summary>The width of a repeated detail column, in twentieths of a point.</summary>
    public OfficeLength? ColumnWidth => CrystalUnits.Length(ColumnWidthTwips);
    internal int? ColumnWidthTwips { get; set; }
    /// <summary>The horizontal space between detail columns.</summary>
    public OfficeLength? ColumnGap => CrystalUnits.Length(ColumnGapTwips);
    internal int? ColumnGapTwips { get; set; }
    /// <summary>The vertical space between repeated detail rows.</summary>
    public OfficeLength? RowGap => CrystalUnits.Length(RowGapTwips);
    internal int? RowGapTwips { get; set; }

    /// <summary>Stored width in twips, if specified.</summary>
    public OfficeLength? Width => CrystalUnits.Length(WidthTwips);
    internal int? WidthTwips { get; set; }
    /// <summary>Stored height in twips, if specified.</summary>
    public OfficeLength? Height => CrystalUnits.Length(HeightTwips);
    internal int? HeightTwips { get; set; }
    /// <summary>Left margin in twips, or null for a printer default.</summary>
    public OfficeLength? LeftMargin => CrystalUnits.Length(LeftTwips);
    internal int? LeftTwips { get; set; }
    /// <summary>Right margin in twips, or null for a printer default.</summary>
    public OfficeLength? RightMargin => CrystalUnits.Length(RightTwips);
    internal int? RightTwips { get; set; }
    /// <summary>Top margin in twips, or null for a printer default.</summary>
    public OfficeLength? TopMargin => CrystalUnits.Length(TopTwips);
    internal int? TopTwips { get; set; }
    /// <summary>Bottom margin in twips, or null for a printer default.</summary>
    public OfficeLength? BottomMargin => CrystalUnits.Length(BottomTwips);
    internal int? BottomTwips { get; set; }
}

/// <summary>A database field declaration. Names do not imply that a binding exists.</summary>
public sealed class CrystalField {
    internal bool IsSingleCharacter { get; init; }

    internal CrystalField(string name, CrystalFieldType dataType) => (Name, DataType) = (name, dataType);

    /// <summary>Name in the report's field list.</summary>
    public string Name { get; }
    /// <summary>Crystal data type, or Unknown if the type is unrecognized.</summary>
    public CrystalFieldType DataType { get; }
}

/// <summary>A group or sort key, independent of whether the engine can compare its values.</summary>
public sealed class CrystalOrder {
    internal (int Pool, int Index) Binding { get; init; }
    internal (string Name, int Pool, int Index)? Parent { get; set; }

    internal CrystalOrder(string field, bool? descending, CrystalGroupInterval? interval) =>
        (Field, Descending, Interval) = (field, descending, interval);

    /// <summary>Referenced field, formula or summary.</summary>
    public string Field { get; }
    /// <summary>Whether the report requests descending order. Null means the order is unresolved.</summary>
    public bool? Descending { get; }
    /// <summary>Calendar grouping interval, if one is specified and understood.</summary>
    public CrystalGroupInterval? Interval { get; }
    /// <summary>For a cross-tab axis, the row or column this key groups.</summary>
    public CrystalGroupAxis? Axis { get; internal set; }
    /// <summary>Referenced caption field for a group or grid axis.</summary>
    public string? Name { get; internal set; }
    /// <summary>Referenced sorting formula for a group or grid axis, including its leading @.</summary>
    public string? OrderFormula { get; internal set; }
    /// <summary>Parent identifier field when the group follows a hierarchy.</summary>
    public string? ParentField => Parent?.Name;
    /// <summary>The requested number of leading groups, when a group limit is present.</summary>
    public int? TopCount { get; internal set; }
}

/// <summary>An aggregate declaration, before record or group selection.</summary>
public sealed class CrystalTotal {
    internal (int Pool, int Index) Binding { get; init; }
    internal (string Name, int Pool, int Index)? Change { get; init; }

    internal CrystalTotal(string? name, string field, CrystalTotalOperation operation) => (Name, Field, Operation) = (name, field, operation);

    /// <summary>The name of a running total.</summary>
    public string? Name { get; }
    /// <summary>Input field or formula.</summary>
    public string Field { get; }
    /// <summary>Aggregate operation.</summary>
    public CrystalTotalOperation Operation { get; }
    /// <summary>Zero for a report summary, one for the outermost group and successively larger values for child groups.</summary>
    public int? GroupLevel { get; internal init; }
    /// <summary>Whether a summary is displayed as a percentage.</summary>
    public bool AsPercentage { get; internal init; }
    /// <summary>Field whose change triggers evaluation of a running total, if applicable.</summary>
    public string? EvaluateOnChange => Change?.Name;
}

/// <summary>One embedded subreport invocation and its parent-to-child bindings.</summary>
public sealed class CrystalSubreport {
    internal CrystalSubreport(CrystalSubreportInvocation invocation, CrystalReportDefinition? definition) {
        Name = invocation.ReportName.Length == 0 ? definition?.Name ?? string.Empty : invocation.ReportName;
        ObjectName = invocation.Site.ObjectName;
        SectionOrdinal = invocation.Site.SectionOrdinal;
        OnDemand = invocation.IsOnDemand;
        Bindings = invocation.Links;
        Links = new ReportReadOnlyList<(string, string)>(invocation.Links.Select(link => (link.SourceReference, link.ParameterName)));
        Definition = definition;
    }

    /// <summary>Authored report name, or an empty string if unavailable.</summary>
    public string Name { get; }
    /// <summary>Object that invokes the child.</summary>
    public string ObjectName { get; }
    /// <summary>Zero-based source section position.</summary>
    public int SectionOrdinal { get; }
    /// <summary>Whether the child is normally opened on demand.</summary>
    public bool OnDemand { get; }
    internal IReadOnlyList<CrystalSubreportLink> Bindings { get; }
    /// <summary>Source references paired with destination parameter names in link order.</summary>
    public IReadOnlyList<(string Source, string Parameter)> Links { get; }
    /// <summary>Child metadata, or null if the child could not be read.</summary>
    public CrystalReportDefinition? Definition { get; }
}
