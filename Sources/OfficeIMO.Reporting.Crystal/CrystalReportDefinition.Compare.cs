namespace OfficeIMO.Reporting.Crystal;

/// <summary>A difference between two authored definitions. Values and formula bodies are omitted.</summary>
public sealed class CrystalChange {
    internal CrystalChange(string location, string property, CrystalChangeKind kind) => (Location, Property, Kind) = (location, property, kind);

    /// <summary>Gets the definition path, using zero-based positions in the first definition. An added item has its position in the second.</summary>
    public string Location { get; }

    /// <summary>Gets the affected property or list.</summary>
    public string Property { get; }

    /// <summary>Gets how the item differs. An unresolved comparison cannot establish equality.</summary>
    public CrystalChangeKind Kind { get; }
}

public sealed partial class CrystalReportDefinition {
    /// <summary>Compares the two authored definitions, including embedded reports, without running either one.</summary>
    /// <remarks>
    /// Preserves source order and compares known properties, links and expressions. For recognized formula syntax,
    /// spaces and comments between identical tokens are ignored unless the formula can display that selection source.
    /// Fields, parameters, formulas, variables and SQL expressions are matched by name, so adding or moving one
    /// does not change the items that use the others. Saved rows and storage details are ignored.
    /// An incomplete read always returns an Unresolved entry, even when the known properties agree.
    /// A QuerySession entry means the stored connections or command SQL can differ, because that part is not interpreted.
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
        private int[] _fields = [];
        private Dictionary<int, int> _formulas = [];

        internal IReadOnlyList<CrystalChange> Run(CrystalReportDefinition left, CrystalReportDefinition right) {
            Report("Report", left, right);
            return new ReportReadOnlyList<CrystalChange>(_changes);
        }

        private void Report(string path, CrystalReportDefinition a, CrystalReportDefinition b) {
            token.ThrowIfCancellationRequested();
            if (!_compared.Add((a, b))) return;
            if (!a.IsComplete || !b.IsComplete) Change(path, "Findings", CrystalChangeKind.Unresolved);
            if (a.QuerySession != b.QuerySession) Change(path, "QuerySession", CrystalChangeKind.Unresolved);
            int[] formulas = Pair(a.Formulas, b.Formulas, x => x.Name, x => x.Kind + "/" + x.Expression);
            _fields = Pair(a.Fields, b.Fields, x => x.Name, x => x.DataType.ToString());
            _formulas = new Dictionary<int, int>();
            for (int i = 0; i < formulas.Length; i++) {
                _formulas[a.Formulas[i].Slot] = formulas[i] < 0 ? -1 : b.Formulas[formulas[i]].Slot;
            }
            Check(path, "Name", a.Name, b.Name);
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
            Paired(path, "Fields", a.Fields, b.Fields, _fields, (at, x, y) => {
                Check(at, "Name", x.Name, y.Name);
                Check(at, "DataType", x.DataType, y.DataType);
                Check(at, "CharacterSort", x.IsSingleCharacter, y.IsSingleCharacter);
            });
            Paired(path, "Parameters", a.Parameters, b.Parameters, Pair(a.Parameters, b.Parameters, x => x.Name), Parameter);
            bool? recordSource = null;
            bool? groupSource = null;
            Paired(path, "Formulas", a.Formulas, b.Formulas, formulas, (at, x, y) => {
                Check(at, "Name", x.Name, y.Name);
                Check(at, "Purpose", x.Kind, y.Kind);
                Check(at, "Syntax", x.Syntax, y.Syntax);
                if (!SameExpression(x, y) || x.Expression != y.Expression && DisplaysSource(x.Kind))
                    Change(at, "Expression");
                Check(at, "Evaluation", x.Evaluation, y.Evaluation);
                Check(at, "ResultType", x.ResultType, y.ResultType);
                Items(at, "Dependencies", x.Operands, y.Operands, (location, first, second) =>
                    Reference(location, "Dependencies", first, second));
            });
            Paired(path, "Variables", a.Variables, b.Variables, Pair(a.Variables, b.Variables, x => x.Name),
                (at, x, y) => Check(at, "Variables", (x.Name, x.DataType, x.Shared), (y.Name, y.DataType, y.Shared)));
            int[] sql = Pair(a.SqlExpressions, b.SqlExpressions, x => x.Name, x => x.Expression);
            Paired(path, "SqlExpressions", a.SqlExpressions, b.SqlExpressions, sql, (at, x, y) => Check(at, "SqlExpressions", x, y));
            for (int i = 0; i < sql.Length; i++) {
                int first = i, second = sql[i];
                if (second < 0) continue;
                Items(FormattableString.Invariant($"{path}/SqlExpressions[{i}]"), "SqlOperands",
                    a.SqlOperands.Where(item => item.Expression == first).ToArray(), b.SqlOperands.Where(item => item.Expression == second).ToArray(),
                    (at, x, y) => Reference(at, "SqlOperands", (x.Name, x.FieldIndex.HasValue ? 0 : -1, x.FieldIndex ?? 0),
                        (y.Name, y.FieldIndex.HasValue ? 0 : -1, y.FieldIndex ?? 0)));
            }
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
                Items(at, "Links", x.Bindings, y.Bindings, (location, first, second) => {
                    Check(location, "Links", (first.ParameterName, first.SelectionField.HasValue), (second.ParameterName, second.SelectionField.HasValue));
                    Reference(location, "Links", (first.SourceReference, (int)first.SourceKind, first.SourceOrdinal),
                        (second.SourceReference, (int)second.SourceKind, second.SourceOrdinal));
                });
                if (x.Definition is { } before && y.Definition is { } after) {
                    var parent = (_fields, _formulas);
                    Report(at, before, after);
                    (_fields, _formulas) = parent;
                }
                else Change(at, "Definition", CrystalChangeKind.Unresolved);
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
                if (formula.Syntax is not (CrystalFormulaSyntax.Crystal or CrystalFormulaSyntax.Basic)) return true;
                var tokens = new CrystalFormulaTokens(formula.Expression, "Formula", formula.Syntax == CrystalFormulaSyntax.Basic);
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
            if (a.Syntax != b.Syntax || a.Syntax is not (CrystalFormulaSyntax.Crystal or CrystalFormulaSyntax.Basic)) return false;
            var left = new CrystalFormulaTokens(a.Expression, "Formula", a.Syntax == CrystalFormulaSyntax.Basic);
            var right = new CrystalFormulaTokens(b.Expression, "Formula", b.Syntax == CrystalFormulaSyntax.Basic);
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
            Optional(path, "LookupField", a.Declaration.Lookup is { } x ? (x.Field, 0, x.Ordinal) : null,
                b.Declaration.Lookup is { } y ? (y.Field, 0, y.Ordinal) : null);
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
            Binding(path, a.Binding, b.Binding);
            Check(path, "Descending", a.Descending, b.Descending);
            Check(path, "Interval", a.Interval, b.Interval);
            Check(path, "Axis", a.Axis, b.Axis);
            Check(path, "Name", a.Name, b.Name);
            Check(path, "OrderFormula", a.OrderFormula, b.OrderFormula);
            Optional(path, "ParentField", a.Parent, b.Parent);
            Check(path, "TopCount", a.TopCount, b.TopCount);
        }

        private void Total(string path, CrystalTotal a, CrystalTotal b) {
            Check(path, "Name", a.Name, b.Name);
            Check(path, "Field", a.Field, b.Field);
            Binding(path, a.Binding, b.Binding);
            Check(path, "Operation", a.Operation, b.Operation);
            Check(path, "GroupLevel", a.GroupLevel, b.GroupLevel);
            Check(path, "AsPercentage", a.AsPercentage, b.AsPercentage);
            Optional(path, "EvaluateOnChange", a.Change, b.Change);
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
            Conditions(path, a.FormatConditions, b.FormatConditions);
            Items(path, "Objects", a.Objects, b.Objects, Item);
        }

        private void Item(string path, CrystalReportObject a, CrystalReportObject b) {
            Check(path, "Name", a.Name, b.Name);
            Check(path, "Kind", a.Kind, b.Kind);
            Check(path, "Field", a.Field, b.Field);
            Binding(path, a.Binding, b.Binding);
            Check(path, "HeadingFor", a.HeadingFor, b.HeadingFor);
            Check(path, "EmbeddedPicture", a.EmbeddedPicture, b.EmbeddedPicture);
            Check(path, "Bounds", (a.LeftTwips, a.TopTwips, a.WidthTwips, a.HeightTwips),
                (b.LeftTwips, b.TopTwips, b.WidthTwips, b.HeightTwips));
            Check(path, "Visibility", (a.Suppressed, a.CanGrow), (b.Suppressed, b.CanGrow));
            Check(path, "Alignment", (a.BaseAlignment, a.ParagraphAlignment), (b.BaseAlignment, b.ParagraphAlignment));
            Check(path, "BackgroundRgb", a.BackgroundRgb, b.BackgroundRgb);
            Check(path, "Border", a.Border, b.Border);
            Check(path, "Drawing", a.Drawing, b.Drawing);
            Check(path, "DrawingPlacement", a.DrawingPlacement, b.DrawingPlacement);
            Check(path, "TextInterpretation", a.TextInterpretation, b.TextInterpretation);
            Check(path, "DateTimeFormat", a.DateTimeFormat, b.DateTimeFormat);
            Check(path, "NumberFormat", (a.NumberFormat, a.NumberCulture, a.SuppressZero),
                (b.NumberFormat, b.NumberCulture, b.SuppressZero));
            Conditions(path, a.FormatConditions, b.FormatConditions);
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
                Binding(at, x.Binding, y.Binding);
                if (x.ColorFormula.HasValue != y.ColorFormula.HasValue
                    || x.ColorFormula is int color && !SameTarget(1, color, y.ColorFormula!.Value)) Change(at, "FontColor");
                Check(at, "DateTimeFormat", x.DateTimeFormat, y.DateTimeFormat);
                Check(at, "Font", (x.FontName, x.FontSize, x.FontWeight, x.Italic, x.Underline, x.StrikeThrough, x.ColorRgb),
                    (y.FontName, y.FontSize, y.FontWeight, y.Italic, y.Underline, y.StrikeThrough, y.ColorRgb));
            });
        }

        private void Conditions(string path, CrystalConditions a, CrystalConditions b) =>
            Items(path, "Conditions", a.Bindings, b.Bindings, (at, x, y) => {
                if (x.Target != y.Target || x.Formula != y.Formula || x.Area != y.Area || !SameTarget(1, x.Ordinal, y.Ordinal))
                    Change(at, "Conditions");
            });

        private void Binding(string path, (int Pool, int Index)? a, (int Pool, int Index)? b) {
            if (a?.Pool != b?.Pool || a is { } x && b is { } y && !SameTarget(x.Pool, x.Index, y.Index)) Change(path, "Binding");
        }

        private void Optional(string path, string name, (string Name, int Pool, int Index)? a, (string Name, int Pool, int Index)? b) {
            if (a is { } x && b is { } y) Reference(path, name, x, y);
            else if (a.HasValue != b.HasValue) Change(path, name);
        }

        private void Reference(string path, string name, (string Name, int Pool, int Index) a, (string Name, int Pool, int Index) b) {
            if (a.Name != b.Name || a.Pool != b.Pool || !SameTarget(a.Pool, a.Index, b.Index)) Change(path, name);
        }

        // A reference stores the position of its field or formula. Two of them can share a name, so the
        // name alone is not enough, and adding a declaration moves the positions after it.
        // Parameter names are unique within a report.
        private bool SameTarget(int pool, int a, int b) => pool switch {
            0 when (uint)a < (uint)_fields.Length => _fields[a] == b,
            1 when _formulas.TryGetValue(a, out int target) => target == b,
            5 => true,
            _ => a == b
        };

        // Exact matches first, then equal names in order. When only renames are left, they pair up in order too.
        private int[] Pair<T>(IReadOnlyList<T> a, IReadOnlyList<T> b, Func<T, string> name, Func<T, string>? detail = null) {
            var pairs = new int[a.Count];
            var taken = new bool[b.Count];
            for (int i = 0; i < pairs.Length; i++) pairs[i] = -1;
            if (detail is not null) Match(item => name(item) + "\0" + detail(item));
            Match(name);
            if (pairs.Count(pair => pair < 0) == taken.Count(used => !used)) Match(_ => string.Empty);
            return pairs;

            void Match(Func<T, string> key) {
                var waiting = new Dictionary<string, Queue<int>>(StringComparer.Ordinal);
                for (int i = 0; i < b.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    if (taken[i]) continue;
                    string text = key(b[i]);
                    if (!waiting.TryGetValue(text, out var positions)) waiting.Add(text, positions = new Queue<int>());
                    positions.Enqueue(i);
                }
                if (waiting.Count == 0) return;
                for (int i = 0; i < pairs.Length; i++) {
                    token.ThrowIfCancellationRequested();
                    if (pairs[i] >= 0 || !waiting.TryGetValue(key(a[i]), out var positions) || positions.Count == 0) continue;
                    taken[pairs[i] = positions.Dequeue()] = true;
                }
            }
        }

        private void Paired<T>(string path, string name, IReadOnlyList<T> a, IReadOnlyList<T> b, int[] pairs, Action<string, T, T> compare) {
            var added = new bool[b.Count];
            for (int i = 0; i < added.Length; i++) added[i] = true;
            for (int i = 0; i < a.Count; i++) {
                string at = Claim(path, name, i);
                if (pairs[i] < 0) Change(at, name, CrystalChangeKind.Removed);
                else {
                    added[pairs[i]] = false;
                    compare(at, a[i], b[pairs[i]]);
                }
            }
            for (int i = 0; i < added.Length; i++) {
                if (added[i]) Change(Claim(path, name, i), name, CrystalChangeKind.Added);
            }
        }

        private void Check<T>(string path, string name, T a, T b) {
            if (!EqualityComparer<T>.Default.Equals(a, b)) Change(path, name);
        }

        private void Values<T>(string path, string name, IReadOnlyList<T> a, IReadOnlyList<T> b) =>
            Items(path, name, a, b, (at, x, y) => Check(at, name, x, y));

        private void Items<T>(string path, string name, IReadOnlyList<T> a, IReadOnlyList<T> b, Action<string, T, T> compare) {
            for (int i = 0; i < Math.Max(a.Count, b.Count); i++) {
                string at = Claim(path, name, i);
                if (i >= a.Count) Change(at, name, CrystalChangeKind.Added);
                else if (i >= b.Count) Change(at, name, CrystalChangeKind.Removed);
                else compare(at, a[i], b[i]);
            }
        }

        private string Claim(string path, string name, int index) {
            token.ThrowIfCancellationRequested();
            if (--_remaining < 0) throw ReportLimit.Work(1_000_000, "Comparison", "The definition comparison exceeds the item limit.");
            return FormattableString.Invariant($"{path}/{name}[{index}]");
        }

        private void Change(string path, string property, CrystalChangeKind kind = CrystalChangeKind.Changed) {
            if (_changes.Count == 100_000) throw ReportLimit.Work(100_000, "Comparison", "The definition comparison exceeds the change limit.");
            _changes.Add(new CrystalChange(path, property, kind));
        }
    }
}
