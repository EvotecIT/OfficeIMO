namespace OfficeIMO.Word.Legacy {
    /// <summary>Reports whether the current document can be encoded by OfficeIMO's bounded native DOC writer.</summary>
    public sealed class DocWriteAssessment {
        internal DocWriteAssessment(bool isSupported, long? encodedByteCount, string diagnosticCode, string message) {
            IsSupported = isSupported;
            EncodedByteCount = encodedByteCount;
            DiagnosticCode = diagnosticCode;
            Message = message;
        }

        /// <summary>Gets whether the current document is inside the native DOC writer's supported subset.</summary>
        public bool IsSupported { get; }

        /// <summary>Gets the encoded size when assessment completed successfully.</summary>
        public long? EncodedByteCount { get; }

        /// <summary>Gets the stable assessment code.</summary>
        public string DiagnosticCode { get; }

        /// <summary>Gets the human-readable assessment detail.</summary>
        public string Message { get; }

        /// <summary>Throws when the document is outside the native DOC writer's supported subset.</summary>
        public DocWriteAssessment EnsureSupported() {
            if (!IsSupported) throw new NotSupportedException(Message);
            return this;
        }
    }
}
