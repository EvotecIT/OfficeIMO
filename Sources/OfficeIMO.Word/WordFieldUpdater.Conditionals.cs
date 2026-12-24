namespace OfficeIMO.Word {
    internal static partial class WordFieldUpdater {
        /// <summary>
        /// Writes the text an <c>IF</c> field selects. Nested fields in the instruction are updated first, so their
        /// results take part in the comparison and in the selected text.
        /// </summary>
        private static WordFieldUpdateResult UpdateIfField(WordDocument document, MutableFieldCandidate candidate, FieldEvaluationState state) {
            if (candidate.IsLocked) {
                return candidate.ToResult(WordFieldType.If, WordFieldUpdateStatus.Skipped, null, "Field is locked and was left unchanged.");
            }

            if (!WordConditionalField.TryEvaluateIf(candidate.ConditionalInstructionText, out string value, out string message)) {
                return candidate.ToResult(WordFieldType.If, WordFieldUpdateStatus.Unsupported, null, message);
            }

            SetResultText(document, candidate, value);
            ClearUpdateMarkUnlessEstimated(candidate, state, estimated: false);
            return candidate.ToResult(WordFieldType.If, WordFieldUpdateStatus.Updated, value, message);
        }
    }
}
