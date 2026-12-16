namespace OfficeIMO.Word.Rtf;

/// <summary>Thin RTF workflow routes over the reusable OfficeIMO.Word engines.</summary>
public static class WordRtfWorkflowExtensions {
    /// <summary>Executes Word mail merge against an RTF template and converts the result back to RTF.</summary>
    public static RtfWordWorkflowResult<WordMailMergeTemplateInspection> MailMerge(
        this RtfDocument template,
        IDictionary<string, string> values,
        bool removeFields = true) {
        ArgumentNullException.ThrowIfNull(template);
        ArgumentNullException.ThrowIfNull(values);

        RtfConversionResult<WordDocument> input = template.ConvertToWordWithEvidence("template");
        using WordDocument word = input.Value;
        WordMailMergeTemplateInspection inspection = WordMailMerge.InspectTemplate(word, values.Keys);
        WordMailMerge.Execute(word, values, removeFields);
        return Complete(word, inspection, input.Report, global::OfficeIMO.OfficeDiagnosticCodes.RtfWordMailMergeCompleted, "Mail merge was executed by OfficeIMO.Word.");
    }

    /// <summary>Replaces text with the OfficeIMO.Word cross-run engine and returns normalized RTF with the number of replacements.</summary>
    /// <param name="document">RTF document to edit.</param>
    /// <param name="text">Text or pattern to find.</param>
    /// <param name="replacement">Replacement text.</param>
    /// <param name="options">Comparison settings. <c>null</c> matches ordinally, ignoring case.</param>
    public static RtfWordWorkflowResult<int> ReplaceAllWithWord(
        this RtfDocument document,
        string text,
        string replacement,
        global::OfficeIMO.OfficeTextSearchOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        RtfConversionResult<WordDocument> input = document.ConvertToWordWithEvidence("source");
        using WordDocument word = input.Value;
        int replacements = word.ReplaceAll(text, replacement, options);
        return Complete(word, replacements, input.Report, global::OfficeIMO.OfficeDiagnosticCodes.RtfWordFindReplaceCompleted, "Find and replace was executed by OfficeIMO.Word.");
    }

    /// <summary>Updates deterministic fields through OfficeIMO.Word and returns its detailed update report.</summary>
    public static RtfWordWorkflowResult<WordFieldUpdateReport> UpdateFields(
        this RtfDocument document,
        WordFieldUpdateOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        RtfConversionResult<WordDocument> input = document.ConvertToWordWithEvidence("source");
        using WordDocument word = input.Value;
        WordFieldUpdateReport workflow = word.UpdateFields(options ?? WordFieldUpdateOptions.Default);
        RtfWordWorkflowResult<WordFieldUpdateReport> result = Complete(word, workflow, input.Report, global::OfficeIMO.OfficeDiagnosticCodes.RtfWordFieldsUpdated, "Fields were evaluated by OfficeIMO.Word.");
        if (workflow.UnsupportedCount > 0 || workflow.ParseErrorCount > 0) {
            result.Report.Add(
                OfficeDiagnosticSeverity.Warning,
                "RtfWordFieldUpdateIncomplete",
                "One or more Word fields could not be evaluated.",
                RtfConversionAction.Omitted,
                feature: "field",
                count: workflow.UnsupportedCount + workflow.ParseErrorCount);
        }

        return result;
    }

    /// <summary>Appends another RTF document through the OfficeIMO.Word merge engine.</summary>
    public static RtfWordWorkflowResult<int> Merge(this RtfDocument document, RtfDocument source) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(source);
        RtfConversionResult<WordDocument> destinationConversion = document.ConvertToWordWithEvidence();
        RtfConversionResult<WordDocument> sourceConversion = source.ConvertToWordWithEvidence();
        using WordDocument destinationWord = destinationConversion.Value;
        using WordDocument sourceWord = sourceConversion.Value;
        destinationWord.AppendDocument(sourceWord);
        var report = new RtfConversionReport();
        report.Merge(destinationConversion.Report);
        report.Merge(sourceConversion.Report);
        return Complete(destinationWord, 1, report, global::OfficeIMO.OfficeDiagnosticCodes.RtfWordMergeCompleted, "One RTF document was appended by OfficeIMO.Word.");
    }

    /// <summary>Compares two RTF documents using the machine-readable OfficeIMO.Word comparison engine.</summary>
    public static RtfWordWorkflowResult<WordComparisonResult> Compare(
        this RtfDocument source,
        RtfDocument target,
        WordComparisonOptions? options = null) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(target);
        RtfConversionResult<WordDocument> sourceConversion = source.ConvertToWordWithEvidence();
        RtfConversionResult<WordDocument> targetConversion = target.ConvertToWordWithEvidence();
        using WordDocument sourceWord = sourceConversion.Value;
        using WordDocument targetWord = targetConversion.Value;
        WordComparisonResult comparison = WordDocumentComparer.Compare(sourceWord, targetWord, options: options);
        var report = new RtfConversionReport();
        report.Merge(sourceConversion.Report);
        report.Merge(targetConversion.Report);
        report.Add(OfficeDiagnosticSeverity.Information, "RtfWordCompareCompleted", "RTF documents were compared by OfficeIMO.Word.", RtfConversionAction.Preserved, feature: "compare");
        return new RtfWordWorkflowResult<WordComparisonResult>(source, comparison, report);
    }

    private static RtfWordWorkflowResult<T> Complete<T>(
        WordDocument word,
        T workflowResult,
        RtfConversionReport inputReport,
        string code,
        string message) {
        RtfConversionResult<RtfDocument> output = word.ConvertToRtfWithEvidence();
        var report = new RtfConversionReport();
        report.Merge(inputReport);
        report.Merge(output.Report);
        report.Add(OfficeDiagnosticSeverity.Information, code, message, RtfConversionAction.Preserved, feature: "word-workflow");
        return new RtfWordWorkflowResult<T>(output.Value, workflowResult, report);
    }

}
