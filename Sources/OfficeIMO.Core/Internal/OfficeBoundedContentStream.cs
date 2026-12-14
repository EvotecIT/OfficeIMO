namespace OfficeIMO.Core.Internal {
    /// <summary>Bounds content an engine holds while it reads or edits. Reaching that limit is invalid data, not an oversized output.</summary>
    internal sealed class OfficeBoundedContentStream(long maximumBytes) : OfficeBoundedMemoryStream(maximumBytes) {
        protected override Exception CreateLimitException(long limit) =>
            new InvalidDataException($"The content exceeds the configured limit of {limit} bytes.");
    }
}
