using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    internal static partial class WordFieldUpdater {
        private static bool TryEvaluateSectionNumber(
            MutableFieldCandidate candidate,
            WordFieldInventory.ParsedFieldInstruction parsed,
            FieldEvaluationState state,
            out string? value,
            out WordFieldUpdateStatus status,
            out string message) {
            value = null;
            status = WordFieldUpdateStatus.Skipped;

            if (candidate.LocationKind != WordFieldLocationKind.Body) {
                message = "SECTION fields outside the document body need Word layout context and were left unchanged.";
                return false;
            }

            if (!state.Positions.TryFindSection(candidate.AnchorElement, out int sectionNumber, out _)) {
                message = "SECTION field position could not be matched to a body section.";
                return false;
            }

            return TryFormatSectionInteger(sectionNumber, parsed, "Updated from OfficeIMO body section order.", out value, out status, out message);
        }

        private static bool TryEvaluateSectionPages(
            MutableFieldCandidate candidate,
            WordFieldInventory.ParsedFieldInstruction parsed,
            FieldEvaluationState state,
            out string? value,
            out WordFieldUpdateStatus status,
            out string message) {
            value = null;
            status = WordFieldUpdateStatus.Skipped;

            if (candidate.LocationKind != WordFieldLocationKind.Body) {
                message = "SECTIONPAGES fields outside the document body need Word layout context and were left unchanged.";
                return false;
            }

            if (!state.Positions.TryFindSection(candidate.AnchorElement, out _, out int sectionPages)) {
                message = "SECTIONPAGES field position could not be matched to a body section.";
                return false;
            }

            return TryFormatSectionInteger(sectionPages, parsed, "Updated from OfficeIMO page-break count for the containing body section.", out value, out status, out message);
        }

        private static bool TryFormatSectionInteger(
            int numericValue,
            WordFieldInventory.ParsedFieldInstruction parsed,
            string successMessage,
            out string? value,
            out WordFieldUpdateStatus status,
            out string message) {
            value = null;
            WordFieldFormat? format = GetLastMeaningfulFormat(parsed.FormatSwitches);

            if (!string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch) && format != null) {
                status = WordFieldUpdateStatus.Unsupported;
                message = "SECTION and SECTIONPAGES fields cannot combine numeric picture and general format switches for deterministic refresh.";
                return false;
            }

            if (!string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch)) {
                return TryFormatNumericField(numericValue, parsed.NumericPictureSwitch, successMessage, out value, out status, out message);
            }

            switch (format) {
                case null:
                    value = numericValue.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    status = WordFieldUpdateStatus.Updated;
                    message = successMessage;
                    return true;
                case WordFieldFormat.Arabic:
                case WordFieldFormat.UpperRoman:
                case WordFieldFormat.LowerRoman:
                case WordFieldFormat.Ordinal:
                case WordFieldFormat.LowerLetter:
                case WordFieldFormat.UpperLetter:
                case WordFieldFormat.Hex:
                case WordFieldFormat.CardText:
                case WordFieldFormat.OrdText:
                case WordFieldFormat.DollarText:
                    if (FindNumberLimit(format.Value, numericValue) is { } limit) {
                        status = WordFieldUpdateStatus.Unsupported;
                        message = $"SECTION and SECTIONPAGES format switch {format.Value} {limit} for deterministic refresh.";
                        return false;
                    }
                    value = FormatSequenceValue(numericValue, new[] { format.Value });
                    status = WordFieldUpdateStatus.Updated;
                    message = $"{successMessage} General numeric format switch was applied.";
                    return true;
                default:
                    status = WordFieldUpdateStatus.Unsupported;
                    message = $"SECTION and SECTIONPAGES format switch {format.Value} is not supported for deterministic refresh.";
                    return false;
            }
        }

        private static int CountExplicitPageAdvances(OfficeXmlNode element) {
            int count = element.Is(FieldNamespace, "p") ? CountParagraphPageBreaks(element) : 0;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(element)) {
                if (node.Is(FieldNamespace, "p")) count += CountParagraphPageBreaks(node);
            }
            return count;
        }

        private static bool HasSectionBoundary(OfficeXmlNode element) => element.Is(FieldNamespace, "p") &&
            element.Child(FieldNamespace, "pPr").Child(FieldNamespace, "sectPr").Exists;

    }
}
