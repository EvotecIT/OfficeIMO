using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Carries the requested chart fidelity through the native chart readers for one projection and
/// collects what was approximated. Readers that run outside a scope behave strictly.
/// </summary>
internal sealed class OfficeOpenXmlChartFidelityScope : IDisposable {
    [ThreadStatic] private static OfficeOpenXmlChartFidelityScope? _current;
    private readonly OfficeOpenXmlChartFidelityScope? _previous;
    private readonly List<string> _approximations = new();
    private readonly Dictionary<(OfficeXmlTree Tree, string Id), OfficeChartPicture?> _pictures;
    private bool _disposed;

    private OfficeOpenXmlChartFidelityScope(OfficeChartFidelity fidelity) {
        Fidelity = fidelity;
        _previous = _current;
        _pictures = _previous?._pictures ?? new();
        _current = this;
    }

    /// <summary>Starts a projection scope on the current thread.</summary>
    internal static OfficeOpenXmlChartFidelityScope Enter(OfficeChartFidelity fidelity) => new(fidelity);

    internal OfficeChartFidelity Fidelity { get; }

    /// <summary>Distinct approximations recorded while this scope was current, in first-seen order.</summary>
    internal IReadOnlyList<string> Approximations => _approximations;

    /// <summary>Whether the current projection may draw an approximation instead of skipping the chart.</summary>
    internal static bool AllowsApproximation => _current?.Fidelity == OfficeChartFidelity.BestEffort;

    /// <summary>Whether a chart is being projected for rendering, as opposed to a caller only reading its data.</summary>
    internal static bool IsProjecting => _current != null;

    /// <summary>A picture of a chart that is being drawn, loaded at its first use. Callers that only read chart data get none.</summary>
    internal static OfficeChartPicture? GetPicture(OfficeXmlTree tree, string id, Func<OfficeChartPicture?> load) {
        if (_current is not { } scope) return null;
        if (!scope._pictures.TryGetValue((tree, id), out OfficeChartPicture? picture)) scope._pictures[(tree, id)] = picture = load();
        return picture;
    }

    /// <summary>
    /// Accepts an approximation in best-effort mode and records it; strict mode throws
    /// <see cref="NotSupportedException"/> with <paramref name="strictReason"/>.
    /// </summary>
    internal static void Approximate(string strictReason, string approximation) {
        if (!AllowsApproximation) throw new NotSupportedException(strictReason);
        Record(approximation);
    }

    /// <summary>Records a substitution that every fidelity draws, such as a General number-format fallback.</summary>
    internal static void Record(string approximation) {
        OfficeOpenXmlChartFidelityScope? scope = _current;
        if (scope == null || string.IsNullOrWhiteSpace(approximation)) return;
        if (!scope._approximations.Contains(approximation)) scope._approximations.Add(approximation);
    }

    /// <summary>Reads formatting whose loss every fidelity draws and reports, such as a chart kind that was drawn without it before.</summary>
    internal static T ReadApproximately<T>(Func<T> read) {
        T result;
        IReadOnlyList<string> approximations;
        using (OfficeOpenXmlChartFidelityScope inner = Enter(OfficeChartFidelity.BestEffort)) {
            result = read();
            approximations = inner.Approximations;
        }
        foreach (string approximation in approximations) Record(approximation);
        return result;
    }

    /// <summary>The number of approximations recorded so far, for <see cref="RollBack"/>.</summary>
    internal static int Checkpoint => _current?._approximations.Count ?? 0;

    /// <summary>Discards approximations recorded by a read that was abandoned for a fallback.</summary>
    internal static void RollBack(int checkpoint) {
        List<string>? approximations = _current?._approximations;
        if (approximations != null && checkpoint < approximations.Count)
            approximations.RemoveRange(checkpoint, approximations.Count - checkpoint);
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        if (ReferenceEquals(_current, this)) _current = _previous;
    }
}
