using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Overrides attachment content sources for one serialization operation.</summary>
internal sealed class EmailAttachmentStreamScope : IDisposable {
    private static readonly AsyncLocal<EmailAttachmentStreamScope?> CurrentScope =
        new AsyncLocal<EmailAttachmentStreamScope?>();
    private readonly EmailAttachmentStreamScope? _previous;
    private readonly IReadOnlyDictionary<EmailAttachment, IEmailContentSource> _sources;
    private bool _disposed;

    private EmailAttachmentStreamScope(IReadOnlyDictionary<EmailAttachment, IEmailContentSource> sources) {
        _sources = sources;
        _previous = CurrentScope.Value;
        CurrentScope.Value = this;
    }

    internal static IDisposable Begin(IReadOnlyDictionary<EmailAttachment, IEmailContentSource> sources) {
        ArgumentNullException.ThrowIfNull(sources);
        return new EmailAttachmentStreamScope(sources);
    }

    internal static bool HasStagedContent(EmailAttachment attachment) =>
        CurrentScope.Value?._sources.ContainsKey(attachment) == true;

    internal static Stream OpenRead(EmailAttachment attachment) {
        ArgumentNullException.ThrowIfNull(attachment);
        if (CurrentScope.Value?._sources.TryGetValue(attachment, out IEmailContentSource? source) == true) {
            Stream stream = source.OpenRead();
            if (stream == null || !stream.CanRead) {
                stream?.Dispose();
                throw new InvalidDataException("The staged attachment source did not return a readable stream.");
            }
            return stream;
        }
        return attachment.OpenContentStream();
    }

    internal static long? GetLength(EmailAttachment attachment) {
        if (attachment.Content != null) return attachment.Content.LongLength;
        if (CurrentScope.Value?._sources.TryGetValue(attachment, out IEmailContentSource? source) == true) {
            return source.Length;
        }
        return attachment.ContentSource?.Length ?? (attachment.Length > 0 ? attachment.Length : (long?)null);
    }

    /// <summary>Copies content of unknown length to a temporary file, which the caller deletes, and returns its length.</summary>
    internal static long CopyToTemporaryFile(EmailAttachment attachment, long maximumBytes, out string path) {
        path = Path.Combine(Path.GetTempPath(),
            string.Concat("OfficeIMO.Email.", Guid.NewGuid().ToString("N"), ".content"));
        try {
            long copied = 0;
            using Stream input = OpenRead(attachment);
            using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read,
                81920, FileOptions.SequentialScan);
            var buffer = new byte[81920];
            int read;
            while ((read = input.Read(buffer, 0, buffer.Length)) != 0) {
                copied = checked(copied + read);
                if (copied > maximumBytes) {
                    throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), copied, maximumBytes);
                }
                output.Write(buffer, 0, read);
            }
            return copied;
        } catch {
            OfficeFileCommit.DeleteIfExists(path);
            throw;
        }
    }

    internal static FileStream OpenTemporaryFile(string path) =>
        new(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, FileOptions.SequentialScan);

    public void Dispose() {
        if (_disposed) return;
        if (!ReferenceEquals(CurrentScope.Value, this)) {
            throw new InvalidOperationException("Attachment stream scopes must be disposed in reverse order.");
        }
        CurrentScope.Value = _previous;
        _disposed = true;
    }
}
