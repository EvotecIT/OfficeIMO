using OfficeIMO.OneNote;
using OfficeIMO.Tool.Commands.OneNote;
using OfficeIMO.Tool.Commands.Reader;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal Task<OneNoteFileExtractionResultDto> ExtractOneNoteFilesAsync(string path, string outputDirectory,
        IReadOnlyList<string>? include = null, long? maxFileBytes = null, CancellationToken cancellationToken = default) {
        string input = _pathPolicy.ResolveInput(path);
        if (!File.Exists(input)) throw new AgentUsageException("The input must be a OneNote section, notebook or package file.");
        if (!OneNoteFileExtraction.IsSupported(input)) {
            throw new AgentUsageException("File extraction reads OneNote sections (.one), notebooks (.onetoc2) and packages (.onepkg).");
        }
        string destination = _pathPolicy.ResolveOutput(outputDirectory);
        ReaderToolPathSafety.EnsureDistinctFile(input, destination);
        OneNoteFileExtractionOptions options;
        try {
            options = OneNoteFileExtraction.CreateOptions(include, maxFileBytes);
        } catch (ArgumentException exception) {
            throw new AgentUsageException(exception.Message, exception);
        }
        try {
            return Task.FromResult(OneNoteFileExtraction.Extract(input, destination, options, IsAllowedAttachment, cancellationToken, _pathPolicy.OpenSharedFile));
        } catch (OneNoteExtractionOutputException exception) {
            throw new AgentUsageException(exception.Message, exception);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or FormatException or IOException) {
            throw new AgentUsageException("The OneNote file could not be read: " + exception.Message, exception);
        }
    }

    /// <summary>Allows an attachment file only when its final target, links included, is inside the allowed roots.</summary>
    private bool IsAllowedAttachment(string path) {
        try {
            _pathPolicy.ResolveInput(path);
            return true;
        } catch (UnauthorizedAccessException) {
            return false;
        } catch (FileNotFoundException) {
            // A missing file stays unresolved and is reported as such; an unreadable link target is refused.
            return !File.Exists(path) && !IsLink(path);
        } catch (IOException) {
            return false;
        }
    }

    private static bool IsLink(string path) {
        try {
            return new FileInfo(path).LinkTarget != null;
        } catch (IOException) {
            return true;
        }
    }
}
