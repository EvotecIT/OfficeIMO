namespace OfficeIMO.Reporting.Crystal;

// Formatting formulas can share their display names. Keep the actual
// target and distinguish an enclosing area from an individual section.
internal readonly record struct CrystalCondition(CrystalPrintProperty Target, string Formula, int Ordinal, bool Area) {
    internal string Property => Target switch {
        CrystalPrintProperty.SectionVisibility or CrystalPrintProperty.ObjectVisibility => "Visibility",
        CrystalPrintProperty.SectionBackgroundColor => "BackgroundColor",
        _ => Target.ToString()
    };

    internal bool Matches(CrystalFormula declaration) {
        if (declaration.Evaluation is not { } attributes || CrystalPrintCondition.Identify(attributes.Selector, declaration.Name) != Target ||
            !CrystalRecordReader.MatchesName(Formula, "@", declaration.Name)) return false;
        return declaration.ResultType == (Target switch {
            CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility or CrystalPrintProperty.NewPageBefore =>
                CrystalSavedFieldType.Boolean,
            CrystalPrintProperty.DisplayString or CrystalPrintProperty.ToolTip => CrystalSavedFieldType.String,
            _ => CrystalSavedFieldType.Number
        });
    }
}

internal sealed class CrystalConditions(List<CrystalCondition> conditions) {
    internal static readonly CrystalConditions Empty = new([]);
    internal IReadOnlyList<CrystalCondition> Bindings { get; } = new ReportReadOnlyList<CrystalCondition>(conditions);
    internal IReadOnlyList<(string, string)> Names { get; } =
        new ReportReadOnlyList<(string, string)>(conditions.Select(c => (c.Property, c.Formula)));
}

/// <summary>A report, page, group or detail section in the source definition.</summary>
public sealed class CrystalSection {
    internal CrystalSection(CrystalSectionKind kind, string name, int heightTwips) =>
        (Kind, Name, HeightTwips) = (kind, name, heightTwips);

    /// <summary>ReportHeader, ReportFooter, PageHeader, PageFooter, GroupHeader, GroupFooter or Detail.</summary>
    public CrystalSectionKind Kind { get; }
    /// <summary>Authored section name, if present.</summary>
    public string Name { get; }
    /// <summary>Design height before growth or suppression.</summary>
    public OfficeLength Height => CrystalUnits.Length(HeightTwips);
    internal int HeightTwips { get; }
    /// <summary>Whether the section is statically suppressed, before conditions.</summary>
    public bool? Suppressed { get; internal set; }
    /// <summary>Whether the section should stay on one page.</summary>
    public bool? KeepTogether { get; internal set; }
    /// <summary>Whether blank output suppresses the section.</summary>
    public bool? SuppressIfBlank { get; internal set; }
    /// <summary>Whether the following sections paint over this one.</summary>
    public bool? Underlay { get; internal set; }
    /// <summary>Objects in the section, in source order.</summary>
    public IReadOnlyList<CrystalReportObject> Objects { get; internal set; } = [];
    /// <summary>Whether this section requests a page break before printing.</summary>
    public bool? NewPageBefore { get; internal set; }
    /// <summary>Whether this section requests a page break after printing.</summary>
    public bool? NewPageAfter { get; internal set; }
    /// <summary>Whether page numbering restarts at the section break.</summary>
    public bool? ResetPageNumber { get; internal set; }
    /// <summary>Whether the section must be positioned at the bottom of the page.</summary>
    public bool? PrintAtBottom { get; internal set; }
    /// <summary>Background RGB value before conditional formatting, when explicitly set.</summary>
    public OfficeColor? BackgroundColor => CrystalUnits.Color(BackgroundRgb);
    internal int? BackgroundRgb { get; set; }
    /// <summary>Whether this group header repeats at the top of a page.</summary>
    public bool? RepeatGroupHeader { get; internal set; }
    /// <summary>Whether this group header starts a group that should fit on one page when possible.</summary>
    public bool? KeepGroupTogether { get; internal set; }
    /// <summary>Formula references that control the section or its enclosing area.</summary>
    public IReadOnlyList<(string Property, string Formula)> Conditions => FormatConditions.Names;
    internal CrystalConditions FormatConditions { get; set; } = CrystalConditions.Empty;
}

/// <summary>One authored object. Missing measurements are unresolved, not zero.</summary>
public sealed class CrystalReportObject {
    internal (int Pool, int Index)? Binding { get; set; }

    internal CrystalReportObject(CrystalObjectKind kind) => Kind = kind;

    /// <summary>Field, Text, Line, Box, Picture, Subreport, Chart, Map or CrossTab.</summary>
    public CrystalObjectKind Kind { get; }
    /// <summary>Authored name.</summary>
    public string? Name { get; internal set; }
    /// <summary>Referenced field, parameter or formula for a bound object.</summary>
    public string? Field { get; internal set; }
    /// <summary>Embedded image dimensions, scale factors (1 means original size) and SHA-256 of the stored image.</summary>
    internal (string Format, int WidthPixels, int HeightPixels, double ScaleX, double ScaleY, string Sha256)? EmbeddedPicture { get; set; }
    /// <summary>Line or box endpoint, width of the stroke, style (Solid, Dot or None), color and rounding.
    /// The right offset is measured from the left margin and the bottom offset from the top of the end section.
    /// The section number and measurements are the authored values, before pagination.</summary>
    internal (int EndSection, int RightTwips, int BottomTwips, int StrokeTwips, string StrokeStyle, int? StrokeRgb, int CornerRadiusTwips)?
        Drawing { get; set; }
    internal (bool HeaderRule, bool AlternateBox, bool FitToBox) DrawingPlacement { get; set; }
    /// <summary>Design width.</summary>
    public OfficeLength? Width => CrystalUnits.Length(WidthTwips);
    internal int? WidthTwips { get; set; }
    /// <summary>Design height. A line can have a signed vertical extent.</summary>
    public OfficeLength? Height => CrystalUnits.Length(HeightTwips);
    internal int? HeightTwips { get; set; }
    /// <summary>Horizontal offset in the section.</summary>
    public OfficeLength? Left => CrystalUnits.Length(LeftTwips);
    internal int? LeftTwips { get; set; }
    /// <summary>Vertical offset in the section.</summary>
    public OfficeLength? Top => CrystalUnits.Length(TopTwips);
    internal int? TopTwips { get; set; }
    /// <summary>Whether the object is statically suppressed, before conditions.</summary>
    public bool? Suppressed { get; internal set; }
    /// <summary>Whether the object can grow vertically.</summary>
    public bool? CanGrow { get; internal set; }
    /// <summary>Horizontal alignment before conditional formatting, or null when the object uses the default for its value.</summary>
    public OfficeAlignment? Alignment => (ParagraphAlignment ?? BaseAlignment) switch {
        "Left" => OfficeAlignment.Left,
        "Center" => OfficeAlignment.Center,
        "Right" => OfficeAlignment.Right,
        "Justify" => OfficeAlignment.Justify,
        _ => null
    };
    internal string? BaseAlignment { get; set; }
    /// <summary>Alignment stored on the paragraph of a text object, before conditional formatting.</summary>
    internal string? ParagraphAlignment { get; set; }
    /// <summary>Field named by a text object that supplies a column heading.</summary>
    public string? HeadingFor { get; internal set; }
    /// <summary>Formula references that control the object.</summary>
    public IReadOnlyList<(string Property, string Formula)> Conditions => FormatConditions.Names;
    internal CrystalConditions FormatConditions { get; set; } = CrystalConditions.Empty;
    /// <summary>Numeric color rules in priority order. A null background retains the object's original fill.</summary>
    internal IReadOnlyList<(string Comparison, decimal Threshold, int TextRgb, int? BackgroundRgb)> Highlights { get; set; } = [];
    /// <summary>The object's background, when set.</summary>
    public OfficeColor? BackgroundColor => CrystalUnits.Color(BackgroundRgb);
    internal int? BackgroundRgb { get; set; }
    /// <summary>Horizontal rules or a full frame, including shadow and line color, when present.</summary>
    internal (string Top, string Bottom, bool Frame, bool Shadow, int ColorRgb)? Border { get; set; }
    /// <summary>The declared text interpretation, when set.</summary>
    internal string? TextInterpretation { get; set; }
    /// <summary>The date pattern and whether to append a twelve-hour clock. The pattern "d" uses the run culture.</summary>
    internal (string Pattern, bool AppendTwelveHourClock)? DateTimeFormat { get; set; }
    /// <summary>The equivalent .NET number format for a recognized numeric style.</summary>
    public string? NumberFormat { get; internal set; }
    /// <summary>The culture used by a numeric style that specifies its own separators.</summary>
    public string? NumberCulture { get; internal set; }
    /// <summary>Whether the object hides a zero value.</summary>
    public bool? SuppressZero { get; internal set; }
    /// <summary>Literal text and embedded references in source order, including their declared fonts.</summary>
    public IReadOnlyList<CrystalTextRun> Runs { get; internal set; } = [];
    /// <summary>Label width, height of the column headings and placement of totals for a recognized cross-tab.</summary>
    internal (int LabelWidthTwips, int HeadingHeightTwips, bool TotalsFirst)? CrossTabLayout { get; set; }
    /// <summary>Authored cell contents in source order. A heading has two null levels. For summaries,
    /// level zero denotes a grand total and positive levels identify groups from the outside in.
    /// Multiple measures in one cell share the same levels.</summary>
    internal IReadOnlyList<(int? RowLevel, int? ColumnLevel, CrystalReportObject Content)> CrossTabCells { get; set; } = [];
    internal bool HasCrossTabAxes { get; set; }
    internal (int Mode, bool Fit)? GridSizing { get; set; }
    /// <summary>The grouping keys local to a chart or cross-tab, in declaration order.</summary>
    public IReadOnlyList<CrystalOrder> Groups { get; internal set; } = [];
    /// <summary>The measures local to this chart or cross-tab.</summary>
    public IReadOnlyList<CrystalTotal> Measures { get; internal set; } = [];
}

/// <summary>One literal, field reference or default font on a report object.</summary>
public sealed class CrystalTextRun {
    internal (int Pool, int Index)? Binding { get; set; }

    internal CrystalTextRun(string? text, string? field) => (Text, Field) = (text, field);

    /// <summary>Static text, including any stored whitespace.</summary>
    public string? Text { get; }
    /// <summary>Embedded field, formula or parameter, if this run is bound.</summary>
    public string? Field { get; }
    /// <summary>The date pattern, Gregorian calendar override and clock display for an embedded field.</summary>
    internal (string Pattern, bool GregorianDate, bool AppendTwelveHourClock)? DateTimeFormat { get; set; }
    /// <summary>Authored font family before substitution.</summary>
    public string? FontName { get; internal set; }
    /// <summary>Authored font size in points.</summary>
    public double? FontSize { get; internal set; }
    /// <summary>Numeric font weight, usually 400 or 700.</summary>
    public int? FontWeight { get; internal set; }
    /// <summary>Whether italic is set.</summary>
    public bool? Italic { get; internal set; }
    /// <summary>Whether underline is set.</summary>
    public bool? Underline { get; internal set; }
    /// <summary>Whether the text is struck out.</summary>
    public bool? StrikeThrough { get; internal set; }
    /// <summary>Base text color as RGB before any conditional formatting.</summary>
    public OfficeColor? Color => CrystalUnits.Color(ColorRgb);
    internal int? ColorRgb { get; set; }
}
