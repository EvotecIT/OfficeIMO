using System.Diagnostics;
using OfficeIMO.Excel;

namespace OfficeIMO.RealWorldCorpus;

/// <summary>
/// Compares the results Excel saved in one workbook with what an engine calculates after those results are discarded.
/// </summary>
internal static class ExcelFormulaLane {
    private const int MaxCausesPerFile = 200;
    private const int MaxSamplesPerCause = 2;
    private const int MaxSamplesPerFile = 40;
    private const int MaxSampleText = 400;

    internal static CorpusExcelFormulaEvidence Probe(byte[] content, string engineName, bool inventoryOnly, bool includeText) {
        var evidence = new CorpusExcelFormulaEvidence();
        Start("saved-results");
        ExcelSavedWorkbook? saved;
        try {
            saved = ExcelSavedFormulas.Read(content);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            evidence.UnreadReason = exception is ExcelSavedFormulasProtectedException ? "encrypted" : "damaged";
            return evidence;
        }
        if (saved == null) {
            evidence.UnreadReason = "format-not-covered";
            return evidence;
        }
        evidence.Format = saved.Format;
        evidence.Formulas = saved.Formulas.Count;
        evidence.FileNotTestableReason = saved.NotTestableReason;
        evidence.WithSavedValue = saved.NotTestableReason == null ? saved.Formulas.Count(formula => formula.Value.Kind != ExcelFormulaValueKind.None) : 0;
        evidence.UncomparedArrayMembers = saved.Members.Count;
        // Without a single result to compare there is nothing to measure, so the engine is not run.
        if (inventoryOnly || evidence.WithSavedValue == 0) {
            if (saved.Formulas.Count > 0) {
                evidence.NotTestable = saved.NotTestableReason != null
                    ? new Dictionary<string, int> { [saved.NotTestableReason] = saved.Formulas.Count }
                    : inventoryOnly ? evidence.NotTestable : new Dictionary<string, int> { [ExcelFormulaAnalysis.NoSavedValue] = saved.Formulas.Count };
            }
            return evidence;
        }

        string stage = "inspect";
        try {
            Start(stage);
            var facts = new Dictionary<(string, int, int), ExcelFormulaFacts>();
            try {
                using ExcelDocument document = OfficeImoFormulaEngine.Open(content);
                facts = ExcelFormulaAnalysis.ReadFacts(document);
            } catch (Exception exception) when (exception is not OutOfMemoryException) {
                // The other engine can still be measured. Every saved result then counts as testable.
                evidence.InspectionException = TypeName(exception);
            }
            var analysis = new ExcelFormulaAnalysis(saved, facts);
            evidence.DependencyGraphTruncated = analysis.Truncated;
            evidence.LongestChain = analysis.Depths.DefaultIfEmpty(0).Max();

            using IExcelFormulaEngine engine = ExcelFormulaEngines.Create(engineName);
            var stopwatch = Stopwatch.StartNew();
            Start(stage = "load");
            engine.Load(content);
            evidence.LoadMilliseconds = stopwatch.ElapsedMilliseconds;
            Start(stage = "discard");
            engine.DiscardResults(saved);
            stopwatch.Restart();
            Start(stage = "calculate");
            engine.Calculate();
            evidence.CalculateMilliseconds = stopwatch.ElapsedMilliseconds;
            Start(stage = "compare");
            Compare(evidence, saved, analysis, engine, includeText);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            evidence.FailureStage = stage;
            evidence.ExceptionType = TypeName(exception);
            evidence.ExceptionMessage = includeText ? Shorten(exception.Message) : null;
        }
        return evidence;
    }

    private static void Compare(CorpusExcelFormulaEvidence evidence, ExcelSavedWorkbook saved, ExcelFormulaAnalysis analysis, IExcelFormulaEngine engine, bool includeText) {
        int count = saved.Formulas.Count;
        var failed = new bool[count];
        var results = new ExcelFormulaValue[count];
        var kinds = new string?[count];
        var notTestable = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int index = 0; index < count; index++) {
            if (analysis.Reasons[index] is { } reason) {
                notTestable[reason] = notTestable.GetValueOrDefault(reason) + 1;
                continue;
            }
            evidence.Testable++;
            ExcelSavedFormula formula = saved.Formulas[index];
            if (!engine.HasFormula(formula)) {
                evidence.NotLoaded++;
                kinds[index] = "formula-not-loaded";
                failed[index] = true;
                continue;
            }
            results[index] = engine.Read(formula);
            switch (ExcelFormulaComparison.Compare(formula.Value, results[index])) {
                case ExcelFormulaMatch.Exact: evidence.Exact++; continue;
                case ExcelFormulaMatch.Tolerant: evidence.Tolerant++; continue;
                case var _ when engine.LacksFunction(analysis.Facts[index], results[index]): evidence.UnsupportedFunction++; kinds[index] = "unsupported-function"; break;
                case ExcelFormulaMatch.NoValue: evidence.NoValue++; kinds[index] = "no-value"; break;
                default: evidence.Mismatch++; kinds[index] = "mismatch"; break;
            }
            failed[index] = true;
        }
        evidence.NotTestable = notTestable;

        int[] roots = analysis.FindRoots(failed);
        var causes = new Dictionary<string, CorpusExcelFormulaCause>(StringComparer.Ordinal);
        int samples = 0;
        var causeByRoot = new Dictionary<int, CorpusExcelFormulaCause>();
        foreach (int root in roots.Where(root => root >= 0)) {
            if (!causeByRoot.TryGetValue(root, out CorpusExcelFormulaCause? cause)) {
                CorpusExcelFormulaCause described = Describe(saved, saved.Formulas[root], analysis.Facts[root], analysis.Depths[root], kinds[root]!, results[root]);
                if (!causes.TryGetValue(described.Key, out cause)) causes.Add(described.Key, cause = described);
                causeByRoot.Add(root, cause);
                cause.Roots++;
                if (includeText && cause.Samples.Count < MaxSamplesPerCause && samples < MaxSamplesPerFile) {
                    samples++;
                    cause.Samples.Add(new CorpusExcelFormulaSample {
                        Cell = "'" + saved.Formulas[root].Sheet + "'!R" + saved.Formulas[root].Row + "C" + saved.Formulas[root].Column,
                        Formula = Shorten(analysis.Facts[root]?.Text ?? "(not read)"),
                        Saved = Shorten(saved.Formulas[root].Value.ToString()),
                        Calculated = Shorten(results[root].ToString())
                    });
                }
            }
            cause.Formulas++;
        }
        evidence.Causes = causes.Values.OrderByDescending(cause => cause.Formulas).ThenBy(cause => cause.Key, StringComparer.Ordinal).Take(MaxCausesPerFile).ToArray();
    }

    // Function names, value kinds, error names and formula features describe the failure without cell contents.
    private static CorpusExcelFormulaCause Describe(ExcelSavedWorkbook workbook, ExcelSavedFormula formula, ExcelFormulaFacts? facts, int depth, string kind, ExcelFormulaValue result) {
        var features = new List<string>(facts?.Features ?? Array.Empty<string>());
        if (formula.IsDataTable) features.Add("data-table");
        if (depth > 256) features.Add("chain-deeper-than-256");
        if (workbook.PrecisionAsDisplayed) features.Add("precision-as-displayed");
        if (workbook.Format == ExcelSavedFormulas.Biff5) features.Add("excel-5-or-95-file");
        if (facts == null) features.Add("not-inspected");
        return new CorpusExcelFormulaCause {
            Kind = kind,
            Saved = formula.Value.Describe(),
            Calculated = kind == "formula-not-loaded" ? "none" : result.Describe(),
            Functions = facts?.Functions.Where(ExcelFormulaFunctions.IsDocumented).Order(StringComparer.Ordinal).ToArray() ?? Array.Empty<string>(),
            Features = features.ToArray()
        };
    }

    private static void Start(string stage) {
        Console.Error.WriteLine(OpenXmlDifferentialProbe.LaneStartPrefix + stage);
        Console.Error.Flush();
    }

    private static string Shorten(string text) => text.Length <= MaxSampleText ? text : text[..MaxSampleText] + "...";
    private static string TypeName(Exception exception) => exception.GetType().FullName ?? exception.GetType().Name;

    internal static CorpusExcelFormulaSummary Summarize(IEnumerable<CorpusFileRecord> files, string engine) {
        CorpusFileRecord[] selected = files.Where(file => file.Selected).ToArray();
        CorpusExcelFormulaEvidence[] evidence = selected.Where(file => file.ExcelFormulaEvidence != null).Select(file => file.ExcelFormulaEvidence!).ToArray();
        CorpusExcelFormulaEvidence[] compared = evidence.Where(item => item.Testable > 0).ToArray();
        CorpusExcelFormulaEvidence[] failed = evidence.Where(item => item.WithSavedValue > 0 && item.FailureStage != null).ToArray();
        return new CorpusExcelFormulaSummary {
            Engine = ExcelFormulaEngines.Describe(engine),
            RelativeTolerance = ExcelFormulaComparison.RelativeTolerance,
            AbsoluteTolerance = ExcelFormulaComparison.AbsoluteTolerance,
            Workbooks = selected.Length,
            WorkbooksWithFormulas = evidence.Count(item => item.Formulas > 0),
            WorkbooksCompared = compared.Length,
            WorkbooksFullyMatching = compared.Count(item => item.Matched == item.Testable),
            WorkbooksFailed = failed.Length,
            WorkbooksNotInspected = evidence.Count(item => item.InspectionException != null),
            FormulasInFailedWorkbooks = failed.Sum(item => item.WithSavedValue),
            FailuresByStage = Tally(failed.Select(item => (item.FailureStage + ": " + item.ExceptionType, 1))),
            WorkbooksNotRead = Tally(evidence.Where(item => item.UnreadReason != null).Select(item => (item.UnreadReason!, 1))
                .Concat(selected.Where(file => file.ExcelFormulaEvidence == null).Select(file => (file.Outcome + (file.ExceptionType == null ? string.Empty : ": " + file.ExceptionType), 1)))),
            Formulas = evidence.Sum(item => item.Formulas),
            Testable = evidence.Sum(item => item.Testable),
            Exact = evidence.Sum(item => item.Exact),
            Tolerant = evidence.Sum(item => item.Tolerant),
            Mismatch = evidence.Sum(item => item.Mismatch),
            NoValue = evidence.Sum(item => item.NoValue),
            UnsupportedFunction = evidence.Sum(item => item.UnsupportedFunction),
            NotLoaded = evidence.Sum(item => item.NotLoaded),
            UncomparedArrayMembers = evidence.Sum(item => item.UncomparedArrayMembers),
            NotTestable = Tally(evidence.SelectMany(item => item.NotTestable.Select(reason => (reason.Key, reason.Value)))),
            Causes = evidence.SelectMany(item => item.Causes).GroupBy(cause => cause.Key, StringComparer.Ordinal)
                .Select(group => new CorpusExcelFormulaCause {
                    Kind = group.First().Kind, Saved = group.First().Saved, Calculated = group.First().Calculated,
                    Functions = group.First().Functions, Features = group.First().Features,
                    Roots = group.Sum(cause => cause.Roots), Formulas = group.Sum(cause => cause.Formulas), Workbooks = group.Count()
                }).OrderByDescending(cause => cause.Formulas).ThenBy(cause => cause.Key, StringComparer.Ordinal).ToArray()
        };
    }

    private static IReadOnlyDictionary<string, int> Tally(IEnumerable<(string Key, int Count)> values) => values
        .GroupBy(value => value.Key, StringComparer.Ordinal)
        .Select(group => (group.Key, Count: group.Sum(value => value.Count)))
        .OrderByDescending(item => item.Count).ThenBy(item => item.Key, StringComparer.Ordinal)
        .ToDictionary(item => item.Key, item => item.Count, StringComparer.Ordinal);
}

internal sealed class CorpusExcelFormulaEvidence {
    public string? Format { get; set; }
    /// <summary>Why the saved results could not be read: damaged, encrypted or a format without a reader here.</summary>
    public string? UnreadReason { get; set; }
    public string? FileNotTestableReason { get; set; }
    public int Formulas { get; set; }
    /// <summary>Formulas with a saved value in a workbook Excel calculated: the most that could have been compared.</summary>
    public int WithSavedValue { get; set; }
    public int UncomparedArrayMembers { get; set; }
    public int Testable { get; set; }
    public int Exact { get; set; }
    public int Tolerant { get; set; }
    public int Mismatch { get; set; }
    public int NoValue { get; set; }
    public int UnsupportedFunction { get; set; }
    public int NotLoaded { get; set; }
    public IReadOnlyDictionary<string, int> NotTestable { get; set; } = new Dictionary<string, int>();
    public int LongestChain { get; set; }
    public bool DependencyGraphTruncated { get; set; }
    public string? InspectionException { get; set; }
    public string? FailureStage { get; set; }
    public string? ExceptionType { get; set; }
    public string? ExceptionMessage { get; set; }
    public long? LoadMilliseconds { get; set; }
    public long? CalculateMilliseconds { get; set; }
    public IReadOnlyList<CorpusExcelFormulaCause> Causes { get; set; } = Array.Empty<CorpusExcelFormulaCause>();
    [System.Text.Json.Serialization.JsonIgnore]
    public int Matched => Exact + Tolerant;
}

internal sealed class CorpusExcelFormulaCause {
    public string Kind { get; set; } = string.Empty;
    public string Saved { get; set; } = string.Empty;
    public string Calculated { get; set; } = string.Empty;
    public IReadOnlyList<string> Functions { get; set; } = Array.Empty<string>();
    public IReadOnlyList<string> Features { get; set; } = Array.Empty<string>();
    /// <summary>Failed formulas whose own inputs were right.</summary>
    public int Roots { get; set; }
    /// <summary>The roots and every failed formula that reads one of them.</summary>
    public int Formulas { get; set; }
    public int Workbooks { get; set; }
    public List<CorpusExcelFormulaSample> Samples { get; set; } = new();
    [System.Text.Json.Serialization.JsonIgnore]
    public string Key => Kind + "|" + Saved + "|" + Calculated + "|" + string.Join(',', Functions) + "|" + string.Join(',', Features);
}

/// <summary>Cell contents of one failure; recorded only when a run opts in to difference text.</summary>
internal sealed class CorpusExcelFormulaSample {
    public string Cell { get; set; } = string.Empty;
    public string Formula { get; set; } = string.Empty;
    public string Saved { get; set; } = string.Empty;
    public string Calculated { get; set; } = string.Empty;
}

internal sealed class CorpusExcelFormulaSummary {
    public string Engine { get; set; } = string.Empty;
    public double RelativeTolerance { get; set; }
    public double AbsoluteTolerance { get; set; }
    public int Workbooks { get; set; }
    public int WorkbooksWithFormulas { get; set; }
    public int WorkbooksCompared { get; set; }
    public int WorkbooksFullyMatching { get; set; }
    public int WorkbooksFailed { get; set; }
    /// <summary>Workbooks whose formulas could not be inspected, so their volatile and external formulas count as testable.</summary>
    public int WorkbooksNotInspected { get; set; }
    public int FormulasInFailedWorkbooks { get; set; }
    public IReadOnlyDictionary<string, int> FailuresByStage { get; set; } = new Dictionary<string, int>();
    public IReadOnlyDictionary<string, int> WorkbooksNotRead { get; set; } = new Dictionary<string, int>();
    public int Formulas { get; set; }
    public int Testable { get; set; }
    public int Exact { get; set; }
    public int Tolerant { get; set; }
    public int Mismatch { get; set; }
    public int NoValue { get; set; }
    public int UnsupportedFunction { get; set; }
    public int NotLoaded { get; set; }
    public int UncomparedArrayMembers { get; set; }
    public IReadOnlyDictionary<string, int> NotTestable { get; set; } = new Dictionary<string, int>();
    public IReadOnlyList<CorpusExcelFormulaCause> Causes { get; set; } = Array.Empty<CorpusExcelFormulaCause>();
    public double? ExactRate => Rate(Exact, Testable);
    public double? AccuracyRate => Rate(Exact + Tolerant, Testable);
    /// <summary>The same matches over the testable formulas plus every saved result in workbooks the engine could not finish.</summary>
    public double? OverallRate => Rate(Exact + Tolerant, Testable + FormulasInFailedWorkbooks);

    private static double? Rate(int matched, int total) => total == 0 ? null : Math.Round((double)matched / total, 6);
}
