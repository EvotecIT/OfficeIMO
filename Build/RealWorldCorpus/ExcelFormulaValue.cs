using System.Globalization;

namespace OfficeIMO.RealWorldCorpus;

internal enum ExcelFormulaValueKind { None, Number, Text, Boolean, Error }

/// <summary>One formula result: saved by Excel, or produced by the engine under test. An empty string is a value; None is not.</summary>
internal readonly struct ExcelFormulaValue {
    private ExcelFormulaValue(ExcelFormulaValueKind kind, double number, string? text) {
        Kind = kind;
        Number = number;
        Text = text;
    }

    internal ExcelFormulaValueKind Kind { get; }
    internal double Number { get; }
    internal string? Text { get; }

    internal static ExcelFormulaValue None => default;
    internal static ExcelFormulaValue FromNumber(double value) => new(ExcelFormulaValueKind.Number, value, null);
    internal static ExcelFormulaValue FromText(string value) => new(ExcelFormulaValueKind.Text, 0D, value);
    internal static ExcelFormulaValue FromBoolean(bool value) => new(ExcelFormulaValueKind.Boolean, value ? 1D : 0D, null);
    internal static ExcelFormulaValue FromError(string value) => new(ExcelFormulaValueKind.Error, 0D, value);

    private static readonly HashSet<string> ExcelErrors = new(StringComparer.Ordinal) {
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!",
        "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#EXTERNAL!", "#PYTHON!", "#TIMEOUT!"
    };

    /// <summary>
    /// The kind for reports. An error names which error it is when Excel has that error; a file can store any other text as
    /// an error, and that would be cell content.
    /// </summary>
    internal string Describe() => Kind switch {
        ExcelFormulaValueKind.Error => ExcelErrors.Contains(Text!) ? Text! : "other error",
        ExcelFormulaValueKind.Text when Text!.Length == 0 => "empty text",
        _ => Kind.ToString().ToLowerInvariant()
    };

    public override string ToString() => Kind switch {
        ExcelFormulaValueKind.Number => Number.ToString("R", CultureInfo.InvariantCulture),
        ExcelFormulaValueKind.Boolean => Number != 0D ? "TRUE" : "FALSE",
        ExcelFormulaValueKind.Text => "\"" + Text + "\"",
        ExcelFormulaValueKind.Error => Text!,
        _ => "(none)"
    };
}

internal enum ExcelFormulaMatch { Exact, Tolerant, Mismatch, NoValue }

internal static class ExcelFormulaComparison {
    /// <summary>Two numbers match with tolerance when they differ by at most this share of the larger one.</summary>
    internal const double RelativeTolerance = 1e-9;
    /// <summary>Or by at most this much, which absorbs what is left when large terms cancel to zero.</summary>
    internal const double AbsoluteTolerance = 1e-9;

    internal static ExcelFormulaMatch Compare(ExcelFormulaValue saved, ExcelFormulaValue actual) {
        if (saved.Kind == ExcelFormulaValueKind.None) throw new ArgumentException("A cell without a saved value cannot be compared.", nameof(saved));
        if (actual.Kind == ExcelFormulaValueKind.None) return ExcelFormulaMatch.NoValue;
        if (saved.Kind != actual.Kind) return ExcelFormulaMatch.Mismatch;
        if (saved.Kind is ExcelFormulaValueKind.Text or ExcelFormulaValueKind.Error) {
            return string.Equals(saved.Text, actual.Text, StringComparison.Ordinal) ? ExcelFormulaMatch.Exact : ExcelFormulaMatch.Mismatch;
        }
        if (saved.Number == actual.Number) return ExcelFormulaMatch.Exact;
        if (saved.Kind == ExcelFormulaValueKind.Boolean || !double.IsFinite(saved.Number) || !double.IsFinite(actual.Number)) return ExcelFormulaMatch.Mismatch;
        double difference = Math.Abs(saved.Number - actual.Number);
        double scale = Math.Max(Math.Abs(saved.Number), Math.Abs(actual.Number));
        return difference <= AbsoluteTolerance || difference <= RelativeTolerance * scale ? ExcelFormulaMatch.Tolerant : ExcelFormulaMatch.Mismatch;
    }
}
