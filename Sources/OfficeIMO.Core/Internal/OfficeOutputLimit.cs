namespace OfficeIMO.Core.Internal {
    /// <summary>Creates and recognizes the failure of a save or conversion whose output reaches its size limit.</summary>
    internal static class OfficeOutputLimit {
        internal static OfficeLimitExceededException Create(string message, long? limit = null, long? actual = null, Exception? innerException = null,
            string limitName = nameof(OfficeOutputOptions.MaxOutputBytes)) =>
            new OfficeLimitExceededException(OfficeLimitOwners.Output, limitName, limit, actual, message, innerException);

        /// <summary>Whether the failure, or one it wraps, is the output size limit. Email writers and image exports name their own owner.
        /// A decoder can use the same limit name for what it unpacks, which is not an output.</summary>
        internal static bool Is(Exception? exception) {
            for (; exception != null; exception = exception.InnerException)
                if (exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Output }
                    or OfficeLimitExceededException { Owner: OfficeLimitOwners.Email or OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch, LimitName: nameof(OfficeOutputOptions.MaxOutputBytes) }) return true;
            return false;
        }

        /// <summary>Runs a writer for content the engine holds itself. Reaching that limit is invalid data, not an oversized output.</summary>
        internal static T ForContent<T>(string message, Func<T> write) {
            try { return write(); }
            catch (OfficeLimitExceededException exception) when (Is(exception)) { throw new InvalidDataException(message); }
        }
    }
}
