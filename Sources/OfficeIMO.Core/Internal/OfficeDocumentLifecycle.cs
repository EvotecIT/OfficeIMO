namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Applies the lifecycle and associated-destination rules shared by Office document packages.
    /// </summary>
    [System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)]
    internal static class OfficeDocumentLifecycle {
        /// <summary>Rejects lifecycle combinations that cannot persist safely.</summary>
        public static void Validate(
            OfficeDocumentAccessMode accessMode,
            OfficeDocumentPersistenceMode persistenceMode,
            string subject) {
            if (accessMode == OfficeDocumentAccessMode.ReadOnly &&
                persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                throw new ArgumentException($"A read-only {subject} cannot use SaveOnDispose persistence.");
            }
        }

        /// <summary>Validates a stream that will always be used as an associated destination.</summary>
        public static void EnsureAssociatedDestination(Stream stream, string parameterName) {
            ArgumentNullException.ThrowIfNull(stream, parameterName);
            if (!stream.CanWrite) {
                throw new ArgumentException("Stream must be writable.", parameterName);
            }
            if (!OfficeStreamWriter.CanReplaceContents(stream)) {
                throw new ArgumentException(
                    "Stream must support seeking when used as an associated destination.",
                    parameterName);
            }
        }

        /// <summary>Validates a source stream when disposal must copy the complete artifact back to it.</summary>
        public static void EnsureSaveOnDisposeDestination(
            Stream stream,
            OfficeDocumentPersistenceMode persistenceMode,
            string parameterName) {
            if (persistenceMode != OfficeDocumentPersistenceMode.SaveOnDispose) return;
            if (!stream.CanWrite) {
                throw new ArgumentException(
                    "Stream must be writable when SaveOnDispose is enabled.",
                    parameterName);
            }
            if (!stream.CanSeek) {
                throw new ArgumentException(
                    "Stream must support seeking when SaveOnDispose is enabled.",
                    parameterName);
            }
        }

        /// <summary>
        /// Returns the caller-owned stream only when it can safely be retained as an editable associated destination.
        /// </summary>
        public static Stream? ResolveAssociatedDestination(
            Stream? stream,
            OfficeDocumentAccessMode accessMode) =>
            accessMode == OfficeDocumentAccessMode.ReadWrite &&
            stream != null &&
            OfficeStreamWriter.CanReplaceContents(stream)
                ? stream
                : null;
    }
}
