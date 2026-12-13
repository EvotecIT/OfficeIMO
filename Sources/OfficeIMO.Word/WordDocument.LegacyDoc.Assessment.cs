namespace OfficeIMO.Word {
    /// <summary>Reports whether the current document can be encoded by OfficeIMO's bounded native DOC writer.</summary>
    public sealed class LegacyDocWriteAssessment {
        internal LegacyDocWriteAssessment(bool isSupported, long? encodedByteCount, string diagnosticCode, string message) {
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
        public LegacyDocWriteAssessment EnsureSupported() {
            if (!IsSupported) throw new NotSupportedException(Message);
            return this;
        }
    }

    public partial class WordDocument {
        /// <summary>
        /// Runs the real native DOC encoder without committing an artifact and returns a structured capability result.
        /// This allocates the candidate DOC bytes so the assessment cannot drift from the writer used by <see cref="Save(Stream, WordSaveOptions?, CancellationToken)"/>.
        /// </summary>
        public LegacyDocWriteAssessment AssessLegacyDocWrite(WordSaveOptions? options = null) {
            options = WordSaveOptions.CreateEffective(options);
            // A package without a main part or body can't be copied for the trial write; report it instead of throwing.
            if (!HasDocumentBody(Model)) {
                return new LegacyDocWriteAssessment(false, null, "legacy-doc-write-unsupported", "The document body is missing.");
            }
            using WordDocument writableClone = CreateWritableSnapshot();
            CopyLegacyDocAssessmentStateTo(writableClone);
            return writableClone.AssessLegacyDocWriteCore(options);
        }

        private static bool HasDocumentBody(OpenXml.WordPackageModel model) {
            if (!model.Package.PartExists(model.MainPartName)) return false;
            OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree document = model.Document;
            return document.FindChild(document.Root, OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML, "body")
                != OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.NoNode;
        }

        private void CopyLegacyDocAssessmentStateTo(WordDocument clone) {
            clone.SourceFormat = SourceFormat;
            clone.IsWord69Source = IsWord69Source;
            clone.AutoUpdateToc = AutoUpdateToc;
            clone._legacyDocImportDiagnostics = _legacyDocImportDiagnostics;
            clone._legacyDocUnsupportedFeatures = _legacyDocUnsupportedFeatures;
            clone._legacyDocPreservedFeatures = _legacyDocPreservedFeatures;
            clone._legacyDocCompoundFeatures = _legacyDocCompoundFeatures;
            clone._legacyDocSourceCompoundFile = _legacyDocSourceCompoundFile;
            clone._legacyDocSourcePath = _legacyDocSourcePath;
            clone._openXmlOriginalPackageBytes = _openXmlOriginalPackageBytes;
        }

        private LegacyDocWriteAssessment AssessLegacyDocWriteCore(WordSaveOptions options) {
            try {
                byte[] bytes = ToBytes(WordFileFormat.Doc, options);
                if (bytes.LongLength > options.MaxOutputBytes) {
                    return new LegacyDocWriteAssessment(
                        false,
                        bytes.LongLength,
                        "legacy-doc-write-output-limit",
                        "The DOC output is larger than the configured MaxOutputBytes limit.");
                }
                return new LegacyDocWriteAssessment(
                    true,
                    bytes.LongLength,
                    "legacy-doc-write-supported",
                    "The document is inside OfficeIMO's tested native DOC writer subset.");
            } catch (NotSupportedException exception) {
                return new LegacyDocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            } catch (WordSignatureSavePolicyException exception) {
                return new LegacyDocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            } catch (InvalidOperationException exception) {
                return new LegacyDocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            }
        }
    }
}
