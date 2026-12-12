#pragma warning disable RS0026 // Path and stream writers require distinct destination types.
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word;

public sealed partial class WordDocument {
    /// <summary>Creates a forward-only DOCX writer with atomic file publication on completion.</summary>
    public static WordDocumentWriter CreateWriter(string path, WordWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options = WordWriterOptions.CreateEffective(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(WordWriterOptions.FileConflict));
        cancellationToken.ThrowIfCancellationRequested();
        string destination = Path.GetFullPath(path);
        if (conflict == OfficeFileCommit.ConflictPolicy.FailIfExists && File.Exists(destination)) throw new IOException("The destination file already exists.");
        Stream file = OfficeFileCommit.CreateTemporaryFile(destination, FileOptions.SequentialScan, out string temporary);
        try {
            return new WordDocumentWriter(file, options, leaveOpen: false, conflict, destination, temporary);
        } catch {
            try { file.Dispose(); }
            finally { File.Delete(temporary); }
            throw;
        }
    }

    /// <summary>Creates a forward-only DOCX writer over a writable stream, including non-seekable streams.</summary>
    /// <remarks>A failed operation may leave a partial package in a caller stream. Use the file overload for atomic publication.</remarks>
    public static WordDocumentWriter CreateWriter(Stream stream, WordWriterOptions? options = null, bool leaveOpen = false,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(stream));
        options = WordWriterOptions.CreateEffective(options);
        cancellationToken.ThrowIfCancellationRequested();
        if (stream.CanSeek) {
            stream.Position = 0;
            stream.SetLength(0);
        }
        try {
            return new WordDocumentWriter(stream, options, leaveOpen, OfficeFileCommit.ConflictPolicy.Replace);
        } catch {
            if (!leaveOpen) stream.Dispose();
            throw;
        }
    }
}
