using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal const string CrystalFormatKeyFileVariable = "OFFICEIMO_CRYSTAL_FORMAT_KEY_FILE";

    internal Task<OfficeReportInspection> InspectReportAsync(string path, CancellationToken cancellationToken) {
        string input = _pathPolicy.ResolveInput(path);
        if (!OfficeReportInspection.Supports(input)) throw new AgentUsageException("Expected an RPT, RDL or RDLC file.");
        if (!File.Exists(input)) throw new FileNotFoundException("Report file was not found.", input);
        return Task.FromResult(OfficeReportInspection.Inspect(input, ReadCrystalFormatKey(input), cancellationToken));
    }

    internal async Task<OfficeReportExportResult> ExportReportAsync(string path, string outputPath, string? dataPath,
        IReadOnlyDictionary<string, string>? parameters, bool useSavedData, bool overwrite, CancellationToken token) {
        var sources = new List<string> { _pathPolicy.ResolveInput(path) };
        var options = OfficeReportExportOptions.UntrustedDefaults;
        if (dataPath != null) sources.Add(options.DataPath = _pathPolicy.ResolveInput(dataPath));
        options.CrystalFormatKey = ReadCrystalFormatKey(sources[0]);
        options.Parameters = parameters?.ToDictionary(pair => pair.Key, pair => (object?)pair.Value, StringComparer.Ordinal);
        options.UseSavedData = useSavedData;
        options.FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail;
        options.PublicationGuard = new ReportPublicationGuard(sources.ConvertAll(source => new AgentConversionPublicationGuard(_pathPolicy, source)));
        return await OfficeReportExportResult.ExportAsync(sources[0], _pathPolicy.ResolveOutput(outputPath), options, token).ConfigureAwait(false);
    }

    // The person who runs the server names the key file. Tool arguments and results never carry the key or its location.
    private static byte[]? ReadCrystalFormatKey(string input) =>
        string.Equals(Path.GetExtension(input), ".rpt", StringComparison.OrdinalIgnoreCase) &&
        Environment.GetEnvironmentVariable(CrystalFormatKeyFileVariable) is { Length: > 0 } path
            ? OfficeReportExportResult.ReadFormatKey(path) : null;

    private sealed class ReportPublicationGuard(IReadOnlyList<AgentConversionPublicationGuard> sources) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) {
            foreach (var source in sources) {
                if (!await source.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false)) return false;
            }
            return true;
        }
    }
}
