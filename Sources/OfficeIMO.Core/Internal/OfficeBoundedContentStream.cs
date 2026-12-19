namespace OfficeIMO.Core.Internal {
    /// <summary>Bounds content an engine holds while it reads or edits. A limit the caller can set names its option; a fixed bound is invalid data.</summary>
    internal sealed class OfficeBoundedContentStream(long maximumBytes, string? owner = null, string? limitName = null) : OfficeBoundedMemoryStream(maximumBytes) {
        protected override Exception CreateLimitException(long limit) {
            string message = $"The content exceeds the configured limit of {limit} bytes.";
            return owner == null || limitName == null
                ? new InvalidDataException(message)
                : new OfficeLimitExceededException(owner, limitName, limit, message: message);
        }
    }
}
