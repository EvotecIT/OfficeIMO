using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal const string CrystalFormatKeyFileVariable = "OFFICEIMO_CRYSTAL_FORMAT_KEY_FILE";

    internal Task<OfficeReportInspection> InspectReportAsync(string path, CancellationToken cancellationToken) {
        string input = _pathPolicy.ResolveInput(path);
        if (!OfficeReportInspection.Supports(input)) throw new AgentUsageException("Expected an RPT, RDL or RDLC file.");
        if (!File.Exists(input)) throw new FileNotFoundException("Report file was not found.", input);
        return RunReportAsync(() => Task.FromResult(OfficeReportInspection.Inspect(input, _pathPolicy.OpenFile, ReadCrystalFormatKey(input), useUntrustedLimits: true, cancellationToken)));
    }

    internal Task<OfficeReportExportResult> ExportReportAsync(string path, string outputPath, string? dataPath,
        IReadOnlyDictionary<string, string>? parameters, string? datasetName, bool useSavedData, bool overwrite, CancellationToken token) {
        var sources = new List<string> { _pathPolicy.ResolveInput(path) };
        var options = OfficeReportExportOptions.UntrustedDefaults;
        if (dataPath != null) sources.Add(options.DataPath = _pathPolicy.ResolveInput(dataPath));
        options.OpenDataFile = _pathPolicy.OpenFile;
        options.Crystal.FormatKey = ReadCrystalFormatKey(sources[0]);
        options.Parameters = parameters?.ToDictionary(pair => pair.Key, pair => (object?)pair.Value, StringComparer.Ordinal);
        options.DatasetName = datasetName;
        options.Crystal.UseSavedData = useSavedData;
        var conversion = new OfficeConversionOptions {
            RouteOptions = options, FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
            PublicationGuard = new ReportPublicationGuard(sources.ConvertAll(source => new AgentConversionPublicationGuard(_pathPolicy, source)))
        };
        string output = _pathPolicy.ResolveOutput(outputPath);
        return RunReportAsync(() => OfficeReportExportResult.ExportAsync(sources[0], output, conversion, token, ConversionInput(sources[0])));
    }

    // An agent can correct a report problem only when it sees the code, so known failures keep their safe message.
    private static async Task<T> RunReportAsync<T>(Func<Task<T>> action) {
        try {
            return await action().ConfigureAwait(false);
        } catch (Exception error) when (error is not AgentUsageException && OfficeReportExportResult.DescribeFailure(error) is not null) {
            throw new AgentUsageException(OfficeReportExportResult.DescribeFailure(error)!);
        } catch (Exception error) when (error is IOException or System.Text.Json.JsonException or System.Xml.XmlException) {
            throw new AgentUsageException(error is IOException ? "The report files could not be read or written, or the output already exists."
                : "The report or its data file is not valid.");
        }
    }

    // The person who runs the server names the key file. Tool arguments and results never carry the key or its location.
    private static byte[]? ReadCrystalFormatKey(string input) {
        if (!string.Equals(Path.GetExtension(input), ".rpt", StringComparison.OrdinalIgnoreCase) ||
            Environment.GetEnvironmentVariable(CrystalFormatKeyFileVariable) is not { Length: > 0 } path) return null;
        try {
            return OfficeReportExportResult.ReadFormatKey(path);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
            throw new AgentUsageException("The format key file configured for this server could not be read.");
        }
    }

    private sealed class ReportPublicationGuard(IReadOnlyList<AgentConversionPublicationGuard> sources) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) {
            foreach (var source in sources) {
                if (!await source.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false)) return false;
            }
            return true;
        }
    }
}
