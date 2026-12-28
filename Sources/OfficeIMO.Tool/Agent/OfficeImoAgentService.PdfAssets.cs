using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal AgentPdfWorkflowResult ExtractPdfAssets(IReadOnlyList<string> paths, string outputDirectory,
        bool compositeSoftMasks, PdfWorkflowSettings settings, int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) {
        settings.Validate();
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string[] inputs = paths.Select(ResolvePdfInput).ToArray();
        string destination = PreparePdfOutput(outputDirectory, inputs, true, false, "extract-assets", maxOutputCharacters);
        var loadOptions = new PdfLoadOptions {
            Password = PdfPassword(settings),
            MaxInputBytes = settings.MaxInputBytes,
            Limits = new PdfReadLimits { MaxPages = settings.MaxPages }
        };
        var extractionOptions = new PdfAssetExtractionOptions {
            CompositeSoftMasks = compositeSoftMasks,
            MaxPages = settings.MaxPages,
            MaxOutputBytes = settings.MaxOutputBytes
        };

        IReadOnlyList<string> files = WriteAssetDirectory(destination, create => {
            var result = new List<string>();
            for (int index = 0; index < inputs.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                using Stream input = _pathPolicy.OpenInput(inputs[index], settings.MaxInputBytes);
                using PdfDocument document = PdfDocument.Load(input, loadOptions, cancellationToken);
                string prefix = inputs.Length == 1 ? string.Empty : (index + 1).ToString("D3", CultureInfo.InvariantCulture) + "/";
                IReadOnlyList<string> bundle = document.ExtractAssetsTo(name => create(prefix + name), extractionOptions, cancellationToken);
                result.AddRange(bundle.Select(name => prefix + name));
            }
            return result;
        }, ValidateOutput, cancellationToken);
        AgentPdfArtifact[] artifacts = files
            .OrderByDescending(static name => Path.GetFileName(name) is "report.json" or "report.html")
            .Select(name => {
                string file = Path.Combine(destination, name.Replace('/', Path.DirectorySeparatorChar));
                return new AgentPdfArtifact { Path = file, SizeBytes = new FileInfo(file).Length };
            }).ToArray();
        return PdfResult("extract-assets", OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None, destination,
            artifacts.Sum(static artifact => artifact.SizeBytes), artifacts, [], maxOutputCharacters);

        void ValidateOutput(string pathToCheck) {
            if (!string.Equals(pathToCheck, _pathPolicy.ResolveOutput(pathToCheck), StringComparison.Ordinal)) {
                throw new UnauthorizedAccessException("The asset output path changed during publication.");
            }
        }
    }

    // Several PDFs share one bundle, so the folder is staged beside the destination and published once.
    private static IReadOnlyList<string> WriteAssetDirectory(string destination,
        Func<Func<string, Stream>, IReadOnlyList<string>> write, Action<string> validatePath, CancellationToken cancellationToken) {
        if (Directory.Exists(destination) || File.Exists(destination))
            throw new IOException("The PDF asset output must be a new directory: " + destination);
        validatePath(destination);
        string staging = OfficeTemporaryDirectory.Create(".pdf-assets-", Path.GetDirectoryName(destination)!);
        try {
            // The private staging folder keeps owner-only access; the published folder gets the usual permissions.
            string bundle = Path.Combine(staging, "assets");
            validatePath(bundle);
            Directory.CreateDirectory(bundle);
            IReadOnlyList<string> paths = write(name => {
                string path = Path.Combine(bundle, name.Replace('/', Path.DirectorySeparatorChar));
                validatePath(path);
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                return new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
            });
            cancellationToken.ThrowIfCancellationRequested();
            validatePath(bundle);
            validatePath(destination);
            OfficeFileCommit.CommitTemporaryDirectory(bundle, destination);
            return paths;
        } finally {
            if (Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
        }
    }
}
