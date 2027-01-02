namespace OfficeIMO.Reporting.Crystal;

// A cached absence matters too. Search must not open or charge any manager twice.
internal readonly record struct CrystalSavedDirectory(bool Present, CrystalSavedIndexCatalog? Index,
    ReportException? Diagnostic = null, bool BlocksLoad = false);

internal sealed partial class CrystalDefinitionReader {
    private IReadOnlyList<(int FieldIndex, string Name)> _savedFields = [];
    internal CrystalSavedDirectory Directory { get; private set; }

    internal void SetDirectory(CrystalSavedDirectory directory) {
        Directory = directory;
        if (directory.Diagnostic is { } problem)
            Note(problem.Code, "DataSourceManager", "The saved record directory could not be fully interpreted.");
        if (directory.Index is not { } index || _missingField) return;

        var fields = new List<(int, string)>(index.Fields.Count);
        foreach (var field in index.Fields) {
            token.ThrowIfCancellationRequested();
            budget.Claim();
            budget.Charge(field.Name);
            fields.Add((field.DeclarationIndex, field.Name));
        }
        _savedFields = new ReportReadOnlyList<(int, string)>(fields);
    }

    internal void UnknownDirectoryPart(int offset) =>
        Note("CRYSTAL_SAVED_CATALOG_PARTIAL", FormattableString.Invariant($"DataSourceManager@{offset}"),
            "Some content at this saved directory offset was not interpreted.");

    private Dictionary<string, long>? ExpectedSavedStreams() {
        if (Directory.Index is not { } index) return null;
        var entries = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase) {
            { index.RecordsName, index.RecordsLength }
        };
        if (index.FormulasName is string formulas) entries.Add(formulas, index.FormulaCache!.Length);
        if (index.MemosName is string memos) entries.Add(memos, index.Memo!.CompressedBytes);
        return entries;
    }

    private void SavedStreamProblem(string code, string name, string message) {
        Note(code, name, message);
        if (Directory.Diagnostic is null)
            Directory = Directory with { Diagnostic = new ReportException(code, prefix + name, message) };
    }
}
