using System.Globalization;

namespace OfficeIMO.Excel {
    internal static partial class ExcelConditionalVisualEvaluator {
        /// <summary>What is known about the cells while the rules of a sheet are applied one after the other.</summary>
        private sealed class Evaluation {
            private const byte NotRead = 0, NoNumber = 1, HasNumber = 2;

            // What the current rule makes of a format, with the fill when a color scale sets one.
            private readonly Dictionary<(ExcelConditionalCellFormat? Format, string? Fill), ExcelConditionalCellFormat> _changed = new();
            private double[]? _numbers;
            private byte[]? _numberStates;
            private bool[]? _stopped;
            // The best priority of a rule that ended a cell, and of one that could not be decided for it.
            private int[]? _stoppingPriorities, _undecidedPriorities;
            private int _omittedPriority = int.MaxValue;

            internal Evaluation(ExcelSheet sheet, ExcelConditionalCells cells) {
                Sheet = sheet;
                Cells = cells;
                Values = new ExcelConditionalRuleValues(sheet);
                Formats = new ExcelConditionalCellFormat?[cells.Count];
            }

            internal ExcelSheet Sheet { get; }

            internal ExcelConditionalCells Cells { get; }

            internal ExcelConditionalRuleValues Values { get; }

            internal ExcelConditionalCellFormat?[] Formats { get; }

            /// <summary>The rules in worksheet order.</summary>
            internal IReadOnlyList<ExcelConditionalFormat> Rules { get; private set; } = Array.Empty<ExcelConditionalFormat>();

            /// <summary>The rules in the order in which they apply.</summary>
            internal IReadOnlyList<ExcelConditionalFormat> OrderedRules { get; private set; } = Array.Empty<ExcelConditionalFormat>();

            /// <summary>The rules that could not be decided for every cell, each listed once.</summary>
            internal List<ExcelConditionalFormat> Undecided { get; } = new();

            /// <summary>Takes the rules, in the order in which they apply, whose work fits what the number of cells allows. Every other rule is reported.</summary>
            internal void SetRules(IReadOnlyList<ExcelConditionalFormat> rules, List<OfficeDiagnostic> diagnostics) {
                long limit = Math.Max(MinimumRuleCells, RuleCellsPerCell * Cells.Count), remaining = limit;
                var ordered = new List<ExcelConditionalFormat>(rules.Count);
                var omitted = new HashSet<ExcelConditionalFormat>();
                var readRanges = new HashSet<string>(StringComparer.Ordinal);
                foreach (ExcelConditionalFormat rule in rules.OrderBy(static rule => NormalizePriority(rule.Priority))) {
                    long work = Cells.CountInspected(rule.Range);
                    bool readsRange = ReadsWholeRange(rule) && !readRanges.Contains(rule.Range);
                    if (readsRange) work += Values.CountInspected(rule.Range);
                    if (work <= remaining) {
                        remaining -= work;
                        if (readsRange) readRanges.Add(rule.Range);
                        ordered.Add(rule);
                        continue;
                    }

                    omitted.Add(rule);
                    if (rule.DifferentialFillColor.HasValue || rule.StopIfTrue) _omittedPriority = Math.Min(_omittedPriority, NormalizePriority(rule.Priority));
                    diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                        OfficeDiagnosticSeverity.Warning,
                        ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded,
                        $"Conditional formatting rule {rule.Type} with priority {rule.Priority.ToString(CultureInfo.InvariantCulture)} was omitted because the rules of the sheet read more than {limit.ToString(CultureInfo.InvariantCulture)} cells.",
                        Sheet.Name + "!" + rule.Range));
                }
                OrderedRules = ordered;
                Rules = omitted.Count == 0 ? rules : rules.Where(rule => !omitted.Contains(rule)).ToArray();
            }

            private static bool ReadsWholeRange(ExcelConditionalFormat rule) => rule.Type is ExcelConditionalFormatType.ColorScale or ExcelConditionalFormatType.DataBar or
                ExcelConditionalFormatType.IconSet or ExcelConditionalFormatType.Top10 or ExcelConditionalFormatType.AboveAverage or
                ExcelConditionalFormatType.DuplicateValues or ExcelConditionalFormatType.UniqueValues;

            internal void StartRule() => _changed.Clear();

            internal bool IsStopped(int index) => _stopped != null && _stopped[index];

            /// <summary>The cells of a rule that no rule before it ended.</summary>
            internal IEnumerable<int> GetOpenCells(ExcelConditionalFormat rule) => Cells.In(rule.Range).Where(index => !IsStopped(index));

            internal bool TryGetNumber(int index, out double value) {
                _numbers ??= new double[Cells.Count];
                _numberStates ??= new byte[Cells.Count];
                if (_numberStates[index] == NotRead) {
                    bool found = TryGetCellNumericValue(Sheet, Cells.Row(index), Cells.Column(index), out value) || TryGetConditionalNumericValue(Cells.Text(index), out value);
                    _numbers[index] = value;
                    _numberStates[index] = found ? HasNumber : NoNumber;
                }
                value = _numbers[index];
                return _numberStates[index] == HasNumber;
            }

            internal List<(int Index, double Value)> GetNumbers(ExcelConditionalFormat rule) => GetNumbers(Cells.In(rule.Range));

            internal List<(int Index, double Value)> GetOpenNumbers(ExcelConditionalFormat rule) => GetNumbers(GetOpenCells(rule));

            internal List<(int Index, double Value)> GetNumbersNotStoppedBefore(ExcelConditionalFormat rule) {
                int priority = NormalizePriority(rule.Priority);
                return GetNumbers(Cells.In(rule.Range).Where(index => _stoppingPriorities == null || _stoppingPriorities[index] >= priority));
            }

            private List<(int Index, double Value)> GetNumbers(IEnumerable<int> indexes) {
                var numbers = new List<(int Index, double Value)>();
                foreach (int index in indexes) {
                    if (TryGetNumber(index, out double value)) numbers.Add((index, value));
                }
                return numbers;
            }

            /// <summary>The numbers of the whole range of a rule, or those of the candidates when only shown texts look like numbers.</summary>
            internal double[] GetRuleNumbers(ExcelConditionalFormat rule, List<(int Index, double Value)> candidates) {
                double[] values = Values.Numbers(rule.Range);
                return values.Length > 0 ? values : candidates.Select(static candidate => candidate.Value).ToArray();
            }

            internal bool HasNumbers(ExcelConditionalFormat rule) => Values.Numbers(rule.Range).Length > 0 || Cells.In(rule.Range).Any(index => TryGetNumber(index, out _));

            internal void Apply(ExcelConditionalFormat rule, int index) {
                ExcelConditionalCellFormat? current = Formats[index];
                if (!_changed.TryGetValue((current, null), out ExcelConditionalCellFormat? format)) _changed.Add((current, null), format = Combine(current, rule));
                Formats[index] = format;
                if (!rule.StopIfTrue) return;
                (_stopped ??= new bool[Cells.Count])[index] = true;
                Lower(ref _stoppingPriorities, index, NormalizePriority(rule.Priority));
            }

            /// <summary>Fills a cell from a color scale unless a rule before it did. A scale ends data bars and icons after it, but no other rule.</summary>
            internal void ApplyScale(ExcelConditionalFormat rule, int index, ExcelConditionalFormatThresholds.ColorScaleEvaluator scale, double value) {
                if (rule.StopIfTrue) Lower(ref _stoppingPriorities, index, NormalizePriority(rule.Priority));
                ExcelConditionalCellFormat? current = Formats[index];
                if (!string.IsNullOrWhiteSpace(current?.FillColorArgb)) return;
                string fill = "FF" + scale.GetRgbHex(value);
                if (!_changed.TryGetValue((current, fill), out ExcelConditionalCellFormat? format)) {
                    format = current?.Copy() ?? new ExcelConditionalCellFormat();
                    format.FillColorArgb = fill;
                    _changed.Add((current, fill), format);
                }
                Formats[index] = format;
            }

            internal void AddUndecided(ExcelConditionalFormat rule, int index) {
                if (Undecided.Count == 0 || !ReferenceEquals(Undecided[Undecided.Count - 1], rule)) Undecided.Add(rule);
                if (rule.DifferentialFillColor.HasValue || rule.StopIfTrue) Lower(ref _undecidedPriorities, index, NormalizePriority(rule.Priority));
            }

            /// <summary>A fill is not known to come first when a rule before it could not be decided or was omitted.</summary>
            internal void ClearUnsureFillPriorities() {
                if (_undecidedPriorities == null && _omittedPriority == int.MaxValue) return;
                var unsure = new Dictionary<ExcelConditionalCellFormat, ExcelConditionalCellFormat>();
                for (int index = 0; index < Formats.Length; index++) {
                    if (Formats[index] is not { FillPriority: int priority } format || Math.Min(_omittedPriority, _undecidedPriorities?[index] ?? int.MaxValue) >= priority) continue;
                    if (!unsure.TryGetValue(format, out ExcelConditionalCellFormat? changed)) {
                        unsure.Add(format, changed = format.Copy());
                        changed.FillPriority = null;
                    }
                    Formats[index] = changed;
                }
            }

            private void Lower(ref int[]? priorities, int index, int priority) {
                if (priorities == null) {
                    priorities = new int[Cells.Count];
                    for (int cell = 0; cell < priorities.Length; cell++) priorities[cell] = int.MaxValue;
                }
                if (priority < priorities[index]) priorities[index] = priority;
            }
        }
    }
}
