using OfficeIMO.Word.Legacy;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Runs the real native DOC encoder without committing an artifact and returns a structured capability result.
        /// This allocates the candidate DOC bytes so the assessment cannot drift from the writer used by <see cref="Save(Stream, WordSaveOptions?, CancellationToken)"/>.
        /// </summary>
        public DocWriteAssessment AssessLegacyDocWrite(WordSaveOptions? options = null) {
            options = WordSaveOptions.CreateEffective(options);
            // A package without a main part or body can't be copied for the trial write; report it instead of throwing.
            if (!HasDocumentBody(Model)) {
                return new DocWriteAssessment(false, null, "legacy-doc-write-unsupported", "The document body is missing.");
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

        private DocWriteAssessment AssessLegacyDocWriteCore(WordSaveOptions options) {
            try {
                byte[] bytes = ToBytes(WordFileFormat.Doc, options);
                if (bytes.LongLength > options.MaxOutputBytes) {
                    return new DocWriteAssessment(
                        false,
                        bytes.LongLength,
                        "legacy-doc-write-output-limit",
                        "The DOC output is larger than the configured MaxOutputBytes limit.");
                }
                return new DocWriteAssessment(
                    true,
                    bytes.LongLength,
                    "legacy-doc-write-supported",
                    "The document is inside OfficeIMO's tested native DOC writer subset.");
            } catch (OfficeConversionException exception) when (exception.InnerException is NotSupportedException refusal) {
                return new DocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    refusal.Message);
            } catch (OfficeConversionException exception) when (exception.Report.Diagnostics.Any(static finding => finding.LossKind != OfficeConversionLossKind.None)) {
                // The refusal lists what the DOC file can't hold; the assessment names those items, not the summary.
                return new DocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    string.Join(" ", exception.Report.Diagnostics
                        .Where(static finding => finding.LossKind != OfficeConversionLossKind.None)
                        .Select(static finding => finding.Message)));
            } catch (NotSupportedException exception) {
                return new DocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            } catch (WordSignatureSavePolicyException exception) {
                return new DocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            } catch (InvalidOperationException exception) {
                return new DocWriteAssessment(
                    false,
                    null,
                    "legacy-doc-write-unsupported",
                    exception.Message);
            }
        }
    }
}
