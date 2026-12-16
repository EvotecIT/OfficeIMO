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

    internal void Reserve(string path) {
        string? directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory) && OfficePath.AreEquivalent(_directory, directory!))
            _names.Add(Path.GetFileName(path));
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

    private bool TryClaim(string name) {
        // Pipeline records arrive one at a time. An existing PDF may be the next source.
        if (_command.MyInvocation.ExpectingInput && name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)
            && File.Exists(Path.Combine(_directory, name))) return false;
        return _names.Add(name);
    }

    private string Claim(string name) {
        string safe = PdfCommandUtilities.GetSafeFileName(name, "attachment.bin");
        if (TryClaim(safe)) return safe;
        string stem = Path.GetFileNameWithoutExtension(safe), extension = Path.GetExtension(safe);
        for (int number = 2; ; number++) {
            string candidate = PdfCommandUtilities.NumberedName(stem, extension, number);
            if (TryClaim(candidate)) return candidate;
        }
    }
}
