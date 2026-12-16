using System.Management.Automation;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Writes extracted PDF payloads into one folder. Names stay unique within a run; an existing file is replaced unless -NoClobber.</summary>
internal sealed class PdfExtractionOutput {
    private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);
    private readonly PSCmdlet _command;
    private readonly string _directory;
    private readonly bool _noClobber;

    internal PdfExtractionOutput(PSCmdlet command, string outputDirectory, bool noClobber) {
        _command = command;
        _directory = OfficePath.ResolveOutput(command.SessionState, outputDirectory, directory: true);
        _noClobber = noClobber;
    }

    /// <summary>Writes one payload and returns its file, or reports the item and returns null when the file cannot be written.</summary>
    internal FileInfo? Write(string name, byte[] bytes, string action) {
        string path = Path.Combine(_directory, Claim(name));
        if (!_command.ShouldProcess(path, action)) return null;
        try {
            Directory.CreateDirectory(_directory);
            OfficeFile.Write(path, stream => stream.Write(bytes, 0, bytes.Length),
                _noClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace);
            return new FileInfo(path);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            _command.WriteError(OfficeError.Create(error, "pdf-extraction-failed", path));
            return null;
        }
    }

    private string Claim(string name) {
        string safe = PdfCommandUtilities.GetSafeFileName(name, "attachment.bin");
        if (_names.Add(safe)) return safe;
        string stem = Path.GetFileNameWithoutExtension(safe), extension = Path.GetExtension(safe);
        for (int number = 2; ; number++) {
            string candidate = PdfCommandUtilities.NumberedName(stem, extension, number);
            if (_names.Add(candidate)) return candidate;
        }
    }
}
