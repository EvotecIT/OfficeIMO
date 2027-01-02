namespace OfficeIMO.Reporting.Crystal;

/// <summary>A difference between two authored definitions. Values and formula bodies are omitted.</summary>
public sealed class CrystalChange {
    internal CrystalChange(string location, string property, string kind) => (Location, Property, Kind) = (location, property, kind);

    /// <summary>Gets the definition path, using zero-based positions for ordered items.</summary>
    public string Location { get; }

    /// <summary>Gets the affected property or list.</summary>
    public string Property { get; }

    /// <summary>Gets Added, Removed, Changed or Unresolved. An unresolved comparison cannot establish equality.</summary>
    public string Kind { get; }
}

public sealed partial class CrystalReportDefinition {
    /// <summary>Compares the two authored definitions, including embedded reports, without running either one.</summary>
    /// <remarks>
    /// Preserves source order and compares known properties, links and expressions. For recognized formula syntax,
    /// spaces and comments between identical tokens are ignored unless the formula can display that selection source.
    /// Saved rows and storage details are ignored.
    /// An incomplete read always returns an Unresolved entry, even when the known properties agree.
    /// </remarks>
    public IReadOnlyList<CrystalChange> Compare(CrystalReportDefinition other, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(other);
        return new Comparison(cancellationToken).Run(this, other);
    }

    private sealed class Comparison(CancellationToken token) {
        private readonly List<CrystalChange> _changes = [];
        private readonly HashSet<(CrystalReportDefinition, CrystalReportDefinition)> _compared = [];
        private int _remaining = 1_000_000;
        private long _formulaCharacters = 64_000_000;

        internal IReadOnlyList<CrystalChange> Run(CrystalReportDefinition left, CrystalReportDefinition right) {
            Report("Report", left, right);
            return new ReportReadOnlyList<CrystalChange>(_changes);
        }

        private void Report(string path, CrystalReportDefinition a, CrystalReportDefinition b) {
            token.ThrowIfCancellationRequested();
            if (!_compared.Add((a, b))) return;
            if (!a.IsComplete || !b.IsComplete) Change(path, "Findings", "Unresolved");
            Check(path, "Name", a.Name, b.Name);
            Check(path, "SaveDataWithReport", a.SaveDataWithReport, b.SaveDataWithReport);
            Check(path, "Title", a.Properties?.Title, b.Properties?.Title);
            Check(path, "Subject", a.Properties?.Subject, b.Properties?.Subject);
            Check(path, "Author", a.Properties?.Author, b.Properties?.Author);
            Check(path, "Comments", a.Properties?.Comments, b.Properties?.Comments);
            Check(path, "Keywords", a.Properties?.Keywords, b.Properties?.Keywords);
            Check(path, "Created", a.Properties?.Created, b.Properties?.Created);
            Check(path, "Modified", a.Properties?.Modified, b.Properties?.Modified);
            var p = a.PageSetup;
            var q = b.PageSetup;
            Check(path, "PageSetup", p.Options, q.Options);
            Check(path, "Paper", (p.Orientation, p.PaperForm, p.WidthTwips, p.HeightTwips,
                    p.RequiresCompactA4, p.EmptyPrinterDirectory, p.Printer?.ActiveOptions),
                (q.Orientation, q.PaperForm, q.WidthTwips, q.HeightTwips,
                    q.RequiresCompactA4, q.EmptyPrinterDirectory, q.Printer?.ActiveOptions));
            Check(path, "Margins", (p.LeftTwips, p.RightTwips, p.TopTwips, p.BottomTwips),
                (q.LeftTwips, q.RightTwips, q.TopTwips, q.BottomTwips));
            Check(path, "Columns", (p.ColumnWidthTwips, p.ColumnGapTwips, p.RowGapTwips),
                (q.ColumnWidthTwips, q.ColumnGapTwips, q.RowGapTwips));
            Items(path, "Fields", a.Fields, b.Fields, (at, x, y) => {
                Check(at, "Name", x.Name, y.Name);
                Check(at, "DataType", x.DataType, y.DataType);
                Check(at, "CharacterSort", x.IsSingleCharacter, y.IsSingleCharacter);
            });
            Items(path, "Parameters", a.Parameters, b.Parameters, Parameter);
            bool? recordSource = null;
            bool? groupSource = null;
            Items(path, "Formulas", a.Formulas, b.Formulas, (at, x, y) => {
                Check(at, "Name", x.Name, y.Name);
                Check(at, "Purpose", x.Kind, y.Kind);
                Check(at, "Syntax", x.Syntax, y.Syntax);
                if (!SameExpression(x, y) || x.Expression != y.Expression && DisplaysSource(x.Kind))
                    Change(at, "Expression");
                Check(at, "Evaluation", x.Evaluation, y.Evaluation);
                Check(at, "ResultType", x.ResultType, y.ResultType);
                Values(at, "Dependencies", x.Operands, y.Operands);
            });
            Values(path, "Variables", a.Variables, b.Variables);
            Values(path, "SqlExpressions", a.SqlExpressions, b.SqlExpressions);
            Values(path, "SqlOperands", a.SqlOperands, b.SqlOperands);
            Items(path, "Groups", a.Groups, b.Groups, Order);
            Items(path, "Sorts", a.Sorts, b.Sorts, Order);
            Items(path, "Summaries", a.Summaries, b.Summaries, Total);
            Items(path, "RunningTotals", a.RunningTotals, b.RunningTotals, Total);
            Items(path, "Sections", a.Sections, b.Sections, Section);
            Items(path, "UnplacedObjects", a.UnplacedObjects, b.UnplacedObjects, Item);
            Items(path, "Subreports", a.Subreports, b.Subreports, (at, x, y) => {
                Check(at, "Name", x.Name, y.Name);
                Check(at, "Placement", (x.ObjectName, x.SectionOrdinal), (y.ObjectName, y.SectionOrdinal));
                Check(at, "OnDemand", x.OnDemand, y.OnDemand);
                Items(at, "Links", x.Bindings, y.Bindings, (location, first, second) =>
                    Check(location, "Links",
                        (first.SourceReference, first.SourceKind, first.SourceOrdinal, first.ParameterName, first.SelectionField),
                        (second.SourceReference, second.SourceKind, second.SourceOrdinal, second.ParameterName, second.SelectionField)));
                if (x.Definition is { } before && y.Definition is { } after) Report(at, before, after);
                else Change(at, "Definition", "Unresolved");
            });

            bool DisplaysSource(int kind) => kind switch {
                1 => recordSource ??= UsesSelection(a, b, "RecordSelection"),
                2 => groupSource ??= UsesSelection(a, b, "GroupSelection"),
                _ => false
            };
        }

        // RecordSelection and GroupSelection return the original authored
        // text, including whitespace. A quoted name or a comment is inert.
        private bool UsesSelection(CrystalReportDefinition a, CrystalReportDefinition b, string name) {
            foreach (var formula in a.Formulas.Concat(b.Formulas)) {
                token.ThrowIfCancellationRequested();
                if (formula.Expression.IndexOf(name, StringComparison.OrdinalIgnoreCase) < 0) continue;
                if (formula.Syntax is not ("Crystal" or "Basic")) return true;
                var tokens = new CrystalFormulaTokens(formula.Expression, "Formula", formula.Syntax == "Basic");
                try {
                    while (true) {
                        token.ThrowIfCancellationRequested();
                        var part = tokens.Read();
                        if (part.Kind == CrystalFormulaTokens.TokenKind.End) break;
                        if (part.Kind == CrystalFormulaTokens.TokenKind.Word && part.Text.Equals(name, StringComparison.OrdinalIgnoreCase))
                            return true;
                    }
                } catch (ReportException) {
                    return true;
                }
            }
            return false;
        }

        private bool SameExpression(CrystalFormula a, CrystalFormula b) {
            _formulaCharacters -= (long)a.Expression.Length + b.Expression.Length;
            if (_formulaCharacters < 0) throw ReportLimit.Work(64_000_000, "Comparison", "The compared formulas exceed the text limit.");
            if (a.Expression == b.Expression) return true;
            if (a.Syntax != b.Syntax || a.Syntax is not ("Crystal" or "Basic")) return false;
            var left = new CrystalFormulaTokens(a.Expression, "Formula", a.Syntax == "Basic");
            var right = new CrystalFormulaTokens(b.Expression, "Formula", b.Syntax == "Basic");
            try {
                while (true) {
                    token.ThrowIfCancellationRequested();
                    var x = left.Read();
                    var y = right.Read();
                    if (x.Kind != y.Kind || x.Text != y.Text) return false;
                    if (x.Kind == CrystalFormulaTokens.TokenKind.End) return true;
                }
            } catch (ReportException) {
                return false;
            }
        }

        private void Parameter(string path, ReportParameter a, ReportParameter b) {
            Check(path, "Name", a.Name, b.Name);
            Check(path, "Prompt", a.Prompt, b.Prompt);
            Check(path, "LookupField", a.Declaration.Lookup, b.Declaration.Lookup);
            Check(path, "IsCommandParameter", a.IsCommandParameter, b.IsCommandParameter);
            Check(path, "ValueType", (a.ValueType, a.IsDateOnly), (b.ValueType, b.IsDateOnly));
            Check(path, "Constraints", (a.AllowsNull, a.AllowsMultipleValues, a.AllowsRange, a.RestrictsToChoices, a.AllowsCustomValues, a.RejectsEmptyText),
                (b.AllowsNull, b.AllowsMultipleValues, b.AllowsRange, b.RestrictsToChoices, b.AllowsCustomValues, b.RejectsEmptyText));
            Check(path, "Bounds", (a.Minimum, a.Maximum, a.MaxLength), (b.Minimum, b.Maximum, b.MaxLength));
            Items(path, "Choices", a.Choices, b.Choices, (at, x, y) => {
                Check(at, "Value", x.Value, y.Value);
                Check(at, "Label", x.Label, y.Label);
            });
        }

        private void Order(string path, CrystalOrder a, CrystalOrder b) {
            Check(path, "Field", a.Field, b.Field);
            Check(path, "Binding", a.Binding, b.Binding);
            Check(path, "Descending", a.Descending, b.Descending);
            Check(path, "Interval", a.Interval, b.Interval);
            Check(path, "Axis", a.Axis, b.Axis);
            Check(path, "Name", a.Name, b.Name);
            Check(path, "OrderFormula", a.OrderFormula, b.OrderFormula);
            Check(path, "ParentField", a.Parent, b.Parent);
            Check(path, "TopCount", a.TopCount, b.TopCount);
        }

        private void Total(string path, CrystalTotal a, CrystalTotal b) {
            Check(path, "Name", a.Name, b.Name);
            Check(path, "Field", a.Field, b.Field);
            Check(path, "Binding", a.Binding, b.Binding);
            Check(path, "Operation", a.Operation, b.Operation);
            Check(path, "GroupLevel", a.GroupLevel, b.GroupLevel);
            Check(path, "AsPercentage", a.AsPercentage, b.AsPercentage);
            Check(path, "EvaluateOnChange", a.Change, b.Change);
        }

        private void Section(string path, CrystalSection a, CrystalSection b) {
            Check(path, "Kind", a.Kind, b.Kind);
            Check(path, "Name", a.Name, b.Name);
            Check(path, "HeightTwips", a.HeightTwips, b.HeightTwips);
            Check(path, "BackgroundRgb", a.BackgroundRgb, b.BackgroundRgb);
            Check(path, "Visibility", (a.Suppressed, a.SuppressIfBlank, a.Underlay), (b.Suppressed, b.SuppressIfBlank, b.Underlay));
            Check(path, "PageBreaks", (a.NewPageBefore, a.NewPageAfter, a.ResetPageNumber, a.PrintAtBottom),
                (b.NewPageBefore, b.NewPageAfter, b.ResetPageNumber, b.PrintAtBottom));
            Check(path, "Grouping", (a.RepeatGroupHeader, a.KeepTogether, a.KeepGroupTogether),
                (b.RepeatGroupHeader, b.KeepTogether, b.KeepGroupTogether));
            Values(path, "Conditions", a.FormatConditions.Bindings, b.FormatConditions.Bindings);
            Items(path, "Objects", a.Objects, b.Objects, Item);
        }

        private void Item(string path, CrystalReportObject a, CrystalReportObject b) {
            Check(path, "Name", a.Name, b.Name);
            Check(path, "Kind", a.Kind, b.Kind);
            Check(path, "Field", a.Field, b.Field);
            Check(path, "Binding", a.Binding, b.Binding);
            Check(path, "HeadingFor", a.HeadingFor, b.HeadingFor);
            Check(path, "EmbeddedPicture", a.EmbeddedPicture, b.EmbeddedPicture);
            Check(path, "Bounds", (a.LeftTwips, a.TopTwips, a.WidthTwips, a.HeightTwips),
                (b.LeftTwips, b.TopTwips, b.WidthTwips, b.HeightTwips));
            Check(path, "Visibility", (a.Suppressed, a.CanGrow), (b.Suppressed, b.CanGrow));
            Check(path, "Alignment", (a.Alignment, a.ParagraphAlignment), (b.Alignment, b.ParagraphAlignment));
            Check(path, "BackgroundRgb", a.BackgroundRgb, b.BackgroundRgb);
            Check(path, "Border", a.Border, b.Border);
            Check(path, "Drawing", a.Drawing, b.Drawing);
            Check(path, "DrawingPlacement", a.DrawingPlacement, b.DrawingPlacement);
            Check(path, "TextInterpretation", a.TextInterpretation, b.TextInterpretation);
            Check(path, "DateTimeFormat", a.DateTimeFormat, b.DateTimeFormat);
            Check(path, "NumberFormat", (a.NumberFormat, a.NumberCulture, a.SuppressZero),
                (b.NumberFormat, b.NumberCulture, b.SuppressZero));
            Values(path, "Conditions", a.FormatConditions.Bindings, b.FormatConditions.Bindings);
            Values(path, "Highlights", a.Highlights, b.Highlights);
            Items(path, "Groups", a.Groups, b.Groups, Order);
            Items(path, "Measures", a.Measures, b.Measures, Total);
            Check(path, "CrossTabLayout", a.CrossTabLayout, b.CrossTabLayout);
            Check(path, "CrossTabAxes", a.HasCrossTabAxes, b.HasCrossTabAxes);
            Check(path, "CrossTabSizing", a.GridSizing, b.GridSizing);
            Items(path, "CrossTabCells", a.CrossTabCells, b.CrossTabCells, (at, x, y) => {
                Check(at, "Levels", (x.RowLevel, x.ColumnLevel), (y.RowLevel, y.ColumnLevel));
                Item(at, x.Content, y.Content);
            });
            Items(path, "Runs", a.Runs, b.Runs, (at, x, y) => {
                Check(at, "Text", x.Text, y.Text);
                Check(at, "Field", x.Field, y.Field);
                Check(at, "Binding", x.Binding, y.Binding);
                Check(at, "DateTimeFormat", x.DateTimeFormat, y.DateTimeFormat);
                Check(at, "Font", (x.FontName, x.FontSize, x.FontWeight, x.Italic, x.Underline, x.StrikeThrough, x.ColorRgb),
                    (y.FontName, y.FontSize, y.FontWeight, y.Italic, y.Underline, y.StrikeThrough, y.ColorRgb));
            });
        }

        private void Check<T>(string path, string name, T a, T b) {
            if (!EqualityComparer<T>.Default.Equals(a, b)) Change(path, name);
        }

        private void Values<T>(string path, string name, IReadOnlyList<T> a, IReadOnlyList<T> b) =>
            Items(path, name, a, b, (at, x, y) => Check(at, name, x, y));

        private void Items<T>(string path, string name, IReadOnlyList<T> a, IReadOnlyList<T> b, Action<string, T, T> compare) {
            for (int i = 0; i < Math.Max(a.Count, b.Count); i++) {
                token.ThrowIfCancellationRequested();
                if (--_remaining < 0) throw ReportLimit.Work(1_000_000, "Comparison", "The definition comparison exceeds the item limit.");
                string at = FormattableString.Invariant($"{path}/{name}[{i}]");
                if (i >= a.Count) Change(at, name, "Added");
                else if (i >= b.Count) Change(at, name, "Removed");
                else compare(at, a[i], b[i]);
            }
        }

        private void Change(string path, string property, string kind = "Changed") {
            if (_changes.Count == 100_000) throw ReportLimit.Work(100_000, "Comparison", "The definition comparison exceeds the change limit.");
            _changes.Add(new CrystalChange(path, property, kind));
        }
    }
}
