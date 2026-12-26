using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Markdown;

internal partial class WordToMarkdownConverter {
    private static void ReportOmission(WordMarkdownExportOptions options, string message, string location) =>
        options.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(OfficeDiagnosticCodes.WordToMarkdownWarning,
            message, OfficeConversionLossKind.Omission, location: location, format: "Word"));

    // Page numbers mean nothing in Markdown, so a table that lists only headings loses nothing.
    /// <summary>A reported copy without the text Word hides, which it doesn't print either, or null when nothing is hidden.</summary>
    internal static WordDocument? LeaveOutHiddenText(WordDocument document, WordMarkdownExportOptions options) {
        WordDocument? visible = document.CreateSnapshotWithoutHiddenText();
        if (visible != null) ReportOmission(options, "Hidden Word text was left out of the Markdown, as Word leaves it out of print.", "HiddenText");
        return visible;
    }

    internal static void ReportOmittedComments(WordDocument document, WordMarkdownExportOptions options) {
        if (document.Comments.Count > 0) ReportOmission(options, "Word comments were left out of Markdown.", "Comments");
    }

    private static void ReportRebuiltTableOfContents(WordMarkdownExportOptions options, bool losesEntries) =>
        options.DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(OfficeDiagnosticCodes.WordToMarkdownWarning,
            losesEntries
                ? "The Word table of contents was written as a marker that Markdown fills from the headings; its entries that are not headings can be missing."
                : "The Word table of contents was written as a marker that Markdown fills from the headings, without page numbers.",
            losesEntries ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None,
            losesEntries ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, "TableOfContents", "Word"));

    private static void ReportOmittedRunningContent(WordSection section, int index, WordMarkdownExportOptions options, CancellationToken token) {
        Check(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default), "Header/default"); Check(section.PageSetup.GetHeader(OfficeHeaderFooterKind.First), "Header/first"); Check(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even), "Header/even");
        Check(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default), "Footer/default"); Check(section.PageSetup.GetFooter(OfficeHeaderFooterKind.First), "Footer/first"); Check(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Even), "Footer/even");
        void Check(WordHeaderFooter? story, string slot) {
            OfficeXmlNode root = story?.Node() ?? default;
            if (root.IsNone) return;
            foreach (OfficeXmlNode item in root.DescendantElements()) {
                token.ThrowIfCancellationRequested();
                if (!item.IsModelElement()) continue;
                if (item.IsW("t") && !string.IsNullOrWhiteSpace(item.InnerText)
                    || IsOmittedRunningContent(item)) {
                    ReportOmission(options, "Word running content was omitted from Markdown because semantic headers and footers are disabled.",
                        "Section " + (index + 1) + "/" + slot);
                    return;
                }
            }
        }
    }

    private static bool IsOmittedRunningContent(OfficeXmlNode item) {
        if (item.Is(WordXml.M, "oMath")) return true;
        if (item.NamespaceId != WordXml.W) return false;
        switch (item.LocalName) {
            case "drawing": case "pict": case "instrText": case "fldChar": case "tbl": case "altChunk":
                return true;
            case "fldSimple":
                return !IsRubyContent(item);
            default:
                return false;
        }
    }
}
