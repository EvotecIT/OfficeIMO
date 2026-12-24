namespace OfficeIMO.IWork.Internal;

/// <summary>Collects projection diagnostics and answers which codes are present without rescanning the list.</summary>
internal sealed class IWorkDiagnosticList : List<IWorkDiagnostic> {
    private readonly HashSet<string> _codes = new(StringComparer.Ordinal);
    private int _indexed;

    /// <summary>Whether a diagnostic with this code was added. The list only grows, so new entries are indexed once.</summary>
    internal bool HasCode(string code) {
        for (; _indexed < Count; _indexed++) _codes.Add(this[_indexed].Code);
        return _codes.Contains(code);
    }
}
