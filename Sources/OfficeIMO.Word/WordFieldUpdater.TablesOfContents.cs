using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    internal static partial class WordFieldUpdater {
        private static void RegenerateTablesOfContents(WordDocument document, FieldEvaluationState state,
            IReadOnlyList<WordTableOfContents> tables) {
            if (tables.Count == 0) {
                return;
            }

            bool anyLocked = false;
            foreach (WordTableOfContents table in tables) {
                OfficeXmlNode control = table.SdtNode;
                bool locked = state.LockedTocFields.Any(field => field.AnchorElement.IsInside(control));
                if (locked) {
                    anyLocked = true;
                    continue;
                }
                table.RegenerateFieldResult();
                state.RegeneratedTablesOfContents.Add(control);
            }

            // The entries are final, so an open-time rebuild that OfficeIMO turned on for these tables is no longer
            // needed. A setting the caller or the loaded file enabled is kept.
            if (!anyLocked && document.TableOfContentEnabledUpdateFieldsOnOpen) {
                document.Settings.UpdateFieldsOnOpen = false;
            }

            if (!anyLocked) document.ResetTableOfContentUpdateQueue();
        }

        private static bool IsLockedToc(MutableFieldCandidate field) => field.IsLocked
            && WordFieldInventory.ParseInstruction(field.InstructionText).FieldType == WordFieldType.TOC;

        private static bool IsInsideTocField(MutableFieldCandidate candidate, IReadOnlyCollection<MutableFieldCandidate> tocFields,
            IReadOnlyList<MutableFieldCandidate> candidates) {
            if (tocFields.Count == 0) return false;
            foreach (MutableFieldCandidate field in ContainingFields(candidate, candidates)) {
                if (field.EndRun.Exists && tocFields.Any(toc => toc.AnchorElement == field.AnchorElement)) return true;
            }
            foreach (MutableFieldCandidate toc in tocFields) {
                if (!string.Equals(candidate.PartUri, toc.PartUri, StringComparison.Ordinal)) continue;
                if (candidate.AnchorElement == toc.AnchorElement) return true;
                if (toc.SimpleField.Exists && candidate.AnchorElement.IsInside(toc.SimpleField)) return true;
            }
            return false;
        }

        private static bool IsInsideRegeneratedTableOfContents(MutableFieldCandidate candidate, FieldEvaluationState state) {
            if (state.RegeneratedTablesOfContents.Count == 0) {
                return false;
            }

            const int W = OfficeXmlNamespaces.WordprocessingML;
            for (OfficeXmlNode node = candidate.AnchorElement.Parent; node.Exists; node = node.Parent) {
                if (node.Is(W, "sdt") && state.RegeneratedTablesOfContents.Contains(node)) {
                    return true;
                }
            }

            return false;
        }
    }
}
