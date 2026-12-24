using System.Globalization;
using System.Text;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    internal static partial class WordFieldUpdater {
        /// <summary>
        /// Evaluates <c>STYLEREF</c> fields that refer to a heading level (<c>STYLEREF 1</c>) or a heading style name
        /// (<c>STYLEREF "Heading 1"</c>) from the main document body: the text of the nearest preceding heading, or its
        /// paragraph number with <c>\n</c>, <c>\w</c> or <c>\s</c>. <c>\s</c> is the form Word writes for chapter
        /// numbers in captions.
        /// </summary>
        private static bool TryEvaluateStyleReference(
            WordDocument document,
            MutableFieldCandidate candidate,
            WordFieldInventory.ParsedFieldInstruction parsed,
            FieldEvaluationState state,
            out string? value,
            out WordFieldUpdateStatus status,
            out string message) {
            value = null;
            status = WordFieldUpdateStatus.Unsupported;
            string? identifier = parsed.Instructions.FirstOrDefault();
            if (string.IsNullOrWhiteSpace(identifier) || !TryGetStyleReferenceHeadingLevel(TrimQuotes(identifier!), out int level)) {
                message = "STYLEREF fields are evaluated only for heading levels and heading style names.";
                return false;
            }

            ReferenceListSwitch? numberSwitch = null;
            bool suppressText = false;
            foreach (string fieldSwitch in parsed.Switches) {
                switch (fieldSwitch.Trim().ToLowerInvariant()) {
                    case "\\n":
                        numberSwitch = ReferenceListSwitch.NoContext;
                        break;
                    case "\\w":
                        numberSwitch = ReferenceListSwitch.FullContext;
                        break;
                    case "\\s":
                        numberSwitch = ReferenceListSwitch.FullContext;
                        suppressText = true;
                        break;
                    case "\\t":
                        suppressText = true;
                        break;
                    default:
                        message = $"STYLEREF field switch {fieldSwitch.Trim()} is not evaluated by OfficeIMO.";
                        return false;
                }
            }

            OfficeXmlNode heading = state.Positions.FindPrecedingHeading(candidate.AnchorElement, level);
            if (heading.IsNone) {
                status = WordFieldUpdateStatus.Skipped;
                message = $"STYLEREF field could not find a preceding Heading {level.ToString(CultureInfo.InvariantCulture)} paragraph in the document body.";
                return false;
            }

            if (numberSwitch == null) {
                return TrySetTextValue(ReadParagraphText(heading), parsed, "Updated from the nearest preceding heading.", out value, out status, out message);
            }

            OfficeXmlNode numbering = ReadNumberingRoot(document);
            if (numbering.IsNone) {
                message = "STYLEREF paragraph-number switch needs numbering definitions in the document.";
                return false;
            }
            Dictionary<int, ReferenceNumberingDefinition> definitions = state.ReferenceNumberingDefinitions ??= BuildReferenceNumberingDefinitions(numbering);
            IReadOnlyDictionary<string, ReferenceParagraphNumbering> styleNumbering = state.ReferenceStyleNumbering ??= BuildReferenceParagraphStyleNumbering(document, numbering);
            if (!state.Positions.TryFindListNumber(heading, definitions, styleNumbering, out ReferenceListNumber? number, out _)) {
                message = "STYLEREF paragraph-number switch could not resolve the number of the referenced heading.";
                return false;
            }

            value = FormatReferenceListNumber(number!, null, numberSwitch.Value, suppressText);
            status = WordFieldUpdateStatus.Updated;
            message = "Updated from the paragraph number of the nearest preceding heading.";
            return true;
        }

        private static bool TryGetStyleReferenceHeadingLevel(string identifier, out int level) {
            if (int.TryParse(identifier, NumberStyles.Integer, CultureInfo.InvariantCulture, out level)) {
                return level is >= 1 and <= 9;
            }
            const string prefix = "heading ";
            level = 0;
            return identifier.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(identifier.Substring(prefix.Length), NumberStyles.Integer, CultureInfo.InvariantCulture, out level) &&
                level is >= 1 and <= 9;
        }

        private static string ReadParagraphText(OfficeXmlNode paragraph) {
            var text = new StringBuilder();
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (node.Is(FieldNamespace, "t")) text.Append(node.InnerText);
                else if (node.Is(FieldNamespace, "tab")) text.Append('\t');
            }
            return text.ToString().Trim();
        }

        /// <summary>
        /// Gives newly inserted fields their results. SEQ fields earlier in the document are evaluated for their
        /// numbering state only; their stored results are left as they are.
        /// </summary>
        internal static void UpdateInsertedFields(WordDocument document, IReadOnlyCollection<OfficeXmlNode> beginRuns) {
            var state = new FieldEvaluationState(document);
            List<MutableFieldCandidate> candidates = EnumerateFields(document);
            // The captions of a document mostly share one instruction.
            var instructions = new Dictionary<string, WordFieldInventory.ParsedFieldInstruction>(StringComparer.Ordinal);
            foreach (MutableFieldCandidate candidate in SortFieldsForEvaluation(candidates)) {
                bool inserted = beginRuns.Contains(candidate.AnchorElement);
                if (!instructions.TryGetValue(candidate.InstructionText, out WordFieldInventory.ParsedFieldInstruction? parsed))
                    instructions.Add(candidate.InstructionText, parsed = WordFieldInventory.ParseInstruction(candidate.InstructionText));
                if (parsed.Diagnostics.Count > 0 || !inserted && parsed.FieldType != WordFieldType.Seq) continue;
                if (TryEvaluate(document, candidate, parsed, state, DateTime.Now, out string? value, out WordFieldUpdateStatus status, out _, out _) &&
                    inserted && status == WordFieldUpdateStatus.Updated) {
                    SetResultText(document, candidate, value!);
                }
            }
        }
    }
}
