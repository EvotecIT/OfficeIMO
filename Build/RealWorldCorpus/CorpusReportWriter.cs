using System.Text;
using System.Text.Json;
using System.Globalization;

namespace OfficeIMO.RealWorldCorpus;

internal static class CorpusReportWriter {
    public static void Write(CorpusReport report, string jsonPath, string markdownPath) {
        Directory.CreateDirectory(Path.GetDirectoryName(jsonPath) ?? ".");
        Directory.CreateDirectory(Path.GetDirectoryName(markdownPath) ?? ".");
        File.WriteAllText(jsonPath, JsonSerializer.Serialize(report, CorpusJson.Options) + Environment.NewLine, new UTF8Encoding(false));
        File.WriteAllText(markdownPath, RenderMarkdown(report), new UTF8Encoding(false));
    }

    internal static string RenderMarkdown(CorpusReport report) {
        var text = new StringBuilder();
        text.AppendLine("# Real-world corpus evidence").AppendLine();
        text.AppendLine("> This is bounded discovery evidence, not a claim that every document, producer, or feature works. " +
                        "The source is a convenience corpus, files are not independent random observations, and this lane does not assess visual fidelity.").AppendLine();
        text.AppendLine("## Provenance").AppendLine();
        text.AppendLine("| Field | Value |");
        text.AppendLine("| --- | --- |");
        text.Append("| Measurement | ").Append(E(report.MeasurementStatus)).AppendLine(" |");
        text.Append("| Corpus | ").Append(E(report.Provenance.CorpusId)).AppendLine(" |");
        text.Append("| Source | ").Append(E(report.Provenance.SourceUri ?? "not recorded")).AppendLine(" |");
        text.Append("| Archive SHA-256 | `").Append(E(report.Provenance.ArchiveSha256 ?? "not recorded")).AppendLine("` |");
        text.Append("| Started UTC | ").Append(report.StartedUtc.ToString("O")).AppendLine(" |");
        text.Append("| Completed UTC | ").Append(report.CompletedUtc.ToString("O")).AppendLine(" |");
        text.Append("| Runtime | ").Append(E(report.Environment.Framework)).Append(" on ").Append(E(report.Environment.OperatingSystem)).AppendLine(" |");
        text.AppendLine().AppendLine("## Recorded limits").AppendLine();
        text.AppendLine("| Input bytes | Traversal entries | Per-file seconds | Workers | Samples per format | Total samples |");
        text.AppendLine("| ---: | ---: | ---: | ---: | ---: | ---: |");
        text.Append("| ").Append(report.Configuration.MaxFileBytes)
            .Append(" | ").Append(report.Configuration.MaxTraversalEntries)
            .Append(" | ").Append(report.Configuration.TimeoutSeconds)
            .Append(" | ").Append(report.Configuration.Parallelism)
            .Append(" | ").Append(report.Configuration.MaxPerFormat)
            .Append(" | ").Append(report.Configuration.MaxTotal)
            .AppendLine(" |");
        text.AppendLine();
        text.AppendLine("| Detection mode | Inspect containers | Detection probe bytes | Detection container entries | Read characters | Read table rows | Compute hashes |");
        text.AppendLine("| --- | --- | ---: | ---: | ---: | ---: | --- |");
        text.Append("| ").Append(report.Configuration.ReaderPolicy.DetectionMode)
            .Append(" | ").Append(report.Configuration.ReaderPolicy.InspectContainers ? "yes" : "no")
            .Append(" | ").Append(report.Configuration.ReaderPolicy.DetectionMaxProbeBytes)
            .Append(" | ").Append(report.Configuration.ReaderPolicy.DetectionMaxContainerEntries)
            .Append(" | ").Append(report.Configuration.ReaderPolicy.ReadMaxCharacters)
            .Append(" | ").Append(report.Configuration.ReaderPolicy.ReadMaxTableRows)
            .Append(" | ").Append(report.Configuration.ReaderPolicy.ComputeHashes ? "yes" : "no")
            .AppendLine(" |");
        text.AppendLine();
        text.AppendLine("| Package bytes | Package parts | Expanded part bytes | Package XML characters | Total expanded bytes | Compression ratio |");
        text.AppendLine("| ---: | ---: | ---: | ---: | ---: | ---: |");
        text.Append("| ").Append(report.Configuration.PackagePolicy.MaxPackageBytes)
            .Append(" | ").Append(report.Configuration.PackagePolicy.MaxPartCount)
            .Append(" | ").Append(report.Configuration.PackagePolicy.MaxPartUncompressedBytes)
            .Append(" | ").Append(report.Configuration.PackagePolicy.MaxXmlCharactersInPart)
            .Append(" | ").Append(report.Configuration.PackagePolicy.MaxTotalUncompressedBytes)
            .Append(" | ").Append(report.Configuration.PackagePolicy.MaxCompressionRatio.ToString(System.Globalization.CultureInfo.InvariantCulture))
            .AppendLine(" |");
        text.AppendLine().AppendLine("## Sample and outcomes").AppendLine();
        text.AppendLine("Selection is deterministic: unique content is ordered by SHA-256 and sampled round-robin across the requested format strata. " +
                        "A stratum with fewer eligible files is reported as underfilled; no other format is relabeled to fill its denominator.").AppendLine();
        text.AppendLine("| Format | Eligible unique | Requested maximum | Selected | Completed | With warnings | With errors | Policy rejected | Failed | Timed out | Underfilled |");
        text.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |");
        foreach (CorpusStratum stratum in report.Strata) {
            text.Append("| ").Append(stratum.Format).Append(" | ").Append(stratum.EligibleUnique)
                .Append(" | ").Append(stratum.RequestedMaximum).Append(" | ").Append(stratum.Selected)
                .Append(" | ").Append(stratum.Completed).Append(" | ").Append(stratum.CompletedWithWarnings)
                .Append(" | ").Append(stratum.CompletedWithErrors).Append(" | ").Append(stratum.RejectedByPolicy)
                .Append(" | ").Append(stratum.Failed).Append(" | ").Append(stratum.TimedOut)
                .Append(" | ").Append(stratum.CorpusUnderfilled ? "yes" : "no").AppendLine(" |");
        }
        text.AppendLine().AppendLine("## Inventory accounting").AppendLine();
        text.AppendLine("| Discovered | Oversize | Classification failed | Classification timed out | Duplicate content | Eligible unique | Selected |");
        text.AppendLine("| ---: | ---: | ---: | ---: | ---: | ---: | ---: |");
        text.Append("| ").Append(report.Totals.Discovered).Append(" | ").Append(report.Totals.Oversize)
            .Append(" | ").Append(report.Totals.ClassificationFailed).Append(" | ").Append(report.Totals.ClassificationTimedOut)
            .Append(" | ").Append(report.Totals.DuplicateContent).Append(" | ").Append(report.Totals.EligibleUnique)
            .Append(" | ").Append(report.Totals.Selected).AppendLine(" |");
        if (report.Configuration.WorkerHeapLimitMegabytes is int heapLimit) {
            text.AppendLine().Append("Each worker process had a ").Append(heapLimit).AppendLine(" MiB heap limit; a file over it fails with `System.OutOfMemoryException`.");
        }
        if (report.Totals.SkippedDeadline > 0) {
            text.AppendLine().Append("The run deadline of ").Append(report.Configuration.DeadlineSeconds).Append(" seconds stopped new work before ")
                .Append(report.Totals.SkippedDeadline).AppendLine(" files were classified or measured; they are counted as `skipped-deadline`.");
        }

        if (report.ExcelFormulas != null) {
            RenderExcelFormulas(text, report, report.ExcelFormulas);
        } else if (report.OpenXmlLanes != null) {
            RenderOpenXmlDifferential(text, report);
        } else {
            RenderPdfDepth(text, report);
        }

        CorpusFileRecord[] observations = report.Files.Where(file => file.Selected &&
            (file.Outcome != CorpusOutcomes.Completed || file.PdfEvidence?.AllStagesSucceeded == false)).ToArray();
        text.AppendLine().AppendLine("## Observations requiring interpretation").AppendLine();
        if (observations.Length == 0) {
            text.AppendLine("No selected file produced warnings, errors, process failures, or timeouts in this run.").AppendLine();
        } else {
            text.AppendLine("| SHA-256 | Source | Format | Outcome | Diagnostics | Exception |");
            text.AppendLine("| --- | --- | --- | --- | --- | --- |");
            foreach (CorpusFileRecord file in observations) {
                string pdfFailures = file.PdfEvidence is null
                    ? string.Empty
                    : string.Join(", ", file.PdfEvidence.Stages.Where(static stage => !stage.Succeeded).Select(static stage => "pdf." + stage.Name));
                string diagnostics = string.Join(", ", file.DiagnosticCodes
                    .Concat(string.IsNullOrEmpty(pdfFailures) ? Array.Empty<string>() : new[] { pdfFailures })
                    .Concat(file.Outcome == CorpusOutcomes.TimedOut && file.FailureStage != null ? new[] { "stopped in " + file.FailureStage } : Array.Empty<string>()));
                text.Append("| `").Append(ShortHash(file.Sha256)).Append("` | ").Append(E(file.SourceName ?? "withheld"))
                    .Append(" | ").Append(file.ContentKind).Append(" | ").Append(E(file.Outcome))
                    .Append(" | ").Append(E(diagnostics))
                    .Append(" | ").Append(E(file.ExceptionType ?? string.Empty)).AppendLine(" |");
            }
            text.AppendLine();
        }
        text.AppendLine("## Interpretation boundary").AppendLine();
        int sampleTarget = report.Configuration.MaxPerFormat;
        string upperBound = Math.Min(100d, 300d / sampleTarget)
            .ToString("0.##", CultureInfo.InvariantCulture);
        text.Append("A target of ").Append(sampleTarget)
            .AppendLine(" unique files per format is large enough to expose many recurring defects while remaining practical for a monthly isolated-process run. " +
                        "The familiar rule-of-three would put an approximate 95% upper bound near " + upperBound +
                        "% after " + sampleTarget + " independent observations with zero failures, " +
                        "but these corpus files are not an independent random sample. That calculation explains the sample budget; it is not a reliability guarantee.")
            .AppendLine();
        text.AppendLine("The lane proves only that OfficeIMO content-detected and attempted its normalized read contract for the recorded hashes under the recorded limits and runtime. " +
                        "The managed first-page render is an operational probe and does not assess visual fidelity. The lane also does not prove editing round trips, semantic preservation of every feature, safety of opening files in another application, or support for unmeasured files. " +
                        "Actionable findings should be minimized into provenance-tracked fixtures and moved to the owning format test suite.");
        return text.ToString().Replace("\r\n", "\n");
    }

    private static void RenderPdfDepth(StringBuilder text, CorpusReport report) {
        text.AppendLine().AppendLine("## PDF quality depth").AppendLine();
        text.AppendLine("Selected PDF files additionally exercise the canonical PDF inspection, semantic recovery, font, image, managed first-page render, mutation-planning, and declared-compliance claim gates in the same isolated worker.").AppendLine();
        text.AppendLine("| Selected PDFs | Deep stages passed | Deep stages | Rendered pages | Mutation plans | Declared claims | Claimable claims | ");
        text.AppendLine("| ---: | ---: | ---: | ---: | ---: | ---: | ---: |");
        text.Append("| ").Append(report.Totals.PdfSelected)
            .Append(" | ").Append(report.Totals.PdfDeepStagesPassed)
            .Append(" | ").Append(report.Totals.PdfDeepStages)
            .Append(" | ").Append(report.Totals.PdfRenderedPages)
            .Append(" | ").Append(report.Totals.PdfMutationPlans)
            .Append(" | ").Append(report.Totals.PdfDeclaredComplianceClaims)
            .Append(" | ").Append(report.Totals.PdfClaimableComplianceClaims).AppendLine(" |");
    }

    private const int MaxFormulaCauses = 60;

    private static void RenderExcelFormulas(StringBuilder text, CorpusReport report, CorpusExcelFormulaSummary summary) {
        text.AppendLine().AppendLine("## Excel formula results").AppendLine();
        text.Append("Engine: ").Append(E(summary.Engine)).AppendLine(".").AppendLine();
        text.AppendLine("Each workbook's saved formula results are discarded, the workbook is recalculated and every formula cell is compared with the value Excel saved. " +
                        "Kinds must agree: a number never matches text, and an empty text is not a missing value. Text and errors match exactly. Numbers match with tolerance when they differ by at most " +
                        summary.RelativeTolerance.ToString("0E0", CultureInfo.InvariantCulture) + " of the larger one, or by at most " +
                        summary.AbsoluteTolerance.ToString("0E0", CultureInfo.InvariantCulture) + ".").AppendLine();
        text.AppendLine("| Measure | Value |");
        text.AppendLine("| --- | ---: |");
        Row("Workbooks selected", summary.Workbooks);
        Row("Workbooks with formulas", summary.WorkbooksWithFormulas);
        Row("Workbooks compared", summary.WorkbooksCompared);
        Row("Workbooks where every testable formula matched", summary.WorkbooksFullyMatching);
        Row("Workbooks the engine did not finish", summary.WorkbooksFailed);
        Row("Workbooks whose formulas could not be inspected for volatile functions and external links", summary.WorkbooksNotInspected);
        Row("Formula cells", summary.Formulas);
        Row("Testable formulas", summary.Testable);
        Row("Exact match", summary.Exact);
        Row("Match with tolerance", summary.Tolerant);
        Row("Mismatch", summary.Mismatch);
        Row("No value produced", summary.NoValue);
        Row("Unsupported function", summary.UnsupportedFunction);
        Row("Formula not loaded", summary.NotLoaded);
        Row("Saved results in workbooks the engine did not finish", summary.FormulasInFailedWorkbooks);
        Row("Array and data table cells not compared", summary.UncomparedArrayMembers);
        text.AppendLine().AppendLine("| Rate | Matches / formulas | Percent |");
        text.AppendLine("| --- | ---: | ---: |");
        int matched = summary.Exact + summary.Tolerant, overall = summary.Testable + summary.FormulasInFailedWorkbooks;
        text.Append("| Exact | ").Append(summary.Exact).Append(" / ").Append(summary.Testable).Append(" | ").Append(Percent(summary.ExactRate)).AppendLine(" |");
        text.Append("| Exact or with tolerance | ").Append(matched).Append(" / ").Append(summary.Testable).Append(" | ").Append(Percent(summary.AccuracyRate)).AppendLine(" |");
        text.Append("| Overall, counting workbooks the engine did not finish as wrong | ").Append(matched).Append(" / ").Append(overall).Append(" | ").Append(Percent(summary.OverallRate)).AppendLine(" |");

        RenderTally(text, "Not testable", "Reason", "Formulas", summary.NotTestable);
        RenderTally(text, "Workbooks the engine did not finish", "Stage and error", "Workbooks", summary.FailuresByStage);
        RenderTally(text, "Workbooks whose saved results were not read", "Reason", "Workbooks", summary.WorkbooksNotRead);

        text.AppendLine().AppendLine("### Causes").AppendLine();
        text.AppendLine("A failure starts at a formula whose own inputs were right. `Formulas` counts it together with the failed formulas that read it, directly or through others.").AppendLine();
        if (summary.Causes.Count == 0) {
            text.AppendLine("None.");
            return;
        }
        text.AppendLine("| Formulas | Starting points | Workbooks | Kind | Saved | Calculated | Functions | Features |");
        text.AppendLine("| ---: | ---: | ---: | --- | --- | --- | --- | --- |");
        foreach (CorpusExcelFormulaCause cause in summary.Causes.Take(MaxFormulaCauses)) {
            text.Append("| ").Append(cause.Formulas).Append(" | ").Append(cause.Roots).Append(" | ").Append(cause.Workbooks).Append(" | ").Append(cause.Kind)
                .Append(" | ").Append(E(cause.Saved)).Append(" | ").Append(E(cause.Calculated)).Append(" | ").Append(E(string.Join(", ", cause.Functions)))
                .Append(" | ").Append(E(string.Join(", ", cause.Features))).AppendLine(" |");
        }
        if (summary.Causes.Count > MaxFormulaCauses) {
            text.AppendLine().Append("The JSON report lists the other ").Append(summary.Causes.Count - MaxFormulaCauses).AppendLine(" causes.");
        }

        void Row(string name, int value) => text.Append("| ").Append(name).Append(" | ").Append(value).AppendLine(" |");
    }

    private static string Percent(double? rate) => rate is double value ? (value * 100).ToString("0.00", CultureInfo.InvariantCulture) + "%" : "n/a";

    private static void RenderTally(StringBuilder text, string title, string key, string unit, IReadOnlyDictionary<string, int> values) {
        if (values.Count == 0) return;
        text.AppendLine().Append("### ").AppendLine(title).AppendLine();
        text.Append("| ").Append(key).Append(" | ").Append(unit).AppendLine(" |");
        text.AppendLine("| --- | ---: |");
        foreach ((string name, int count) in values) text.Append("| ").Append(E(name)).Append(" | ").Append(count).AppendLine(" |");
    }

    private const int MaxDifferenceRows = 300;

    private static void RenderOpenXmlDifferential(StringBuilder text, CorpusReport report) {
        text.AppendLine().AppendLine("## Open XML differential").AppendLine();
        text.AppendLine("Each selected package is read by OfficeIMO's own Open XML layer and by the Open XML SDK, which is the reference. " +
                        "`package` compares parts, content types and relationships with System.IO.Packaging; the paragraph lanes compare " +
                        "each paragraph's text with the SDK's `InnerText`; the projection lanes compare the Reader's text projection with its " +
                        "document-model projection. The match rate counts files the reference read: `sdk-error` and `both-reject` are listed but not in its denominator. " +
                        "`unavailable` means this checkout does not have that owned path. " +
                        "`save-round-trip` (opt-in) loads each package into its editor, saves it unchanged and compares the saved package with the input: " +
                        "parts, content types and relationships, binary parts by hash, and per part the elements in each namespace, " +
                        "`mc:AlternateContent`, `extLst` extensions by URI and custom XML.").AppendLine();
        if (report.Provenance.Sources is { Count: > 0 } sources) {
            text.AppendLine("| Source | Commit | License | Files | Content SHA-256 | Verified |");
            text.AppendLine("| --- | --- | --- | ---: | --- | --- |");
            foreach (CorpusSourceProvenance source in sources) {
                text.Append("| ").Append(E(source.Name)).Append(" | `").Append(E(source.Commit)).Append("` | ").Append(E(source.License))
                    .Append(" | ").Append(source.FileCount).Append(" | `").Append(E(source.ContentSha256)).Append("` | ")
                    .Append(source.Verified ? "yes" : "no").AppendLine(" |");
            }
            text.AppendLine();
        }
        text.AppendLine("| Lane | Files | Match | Mismatch | Our error | SDK error | Both reject | Unavailable | Match rate |");
        text.AppendLine("| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |");
        foreach (CorpusOpenXmlLaneSummary lane in report.OpenXmlLanes!) {
            text.Append("| ").Append(lane.Lane).Append(" | ").Append(lane.Files).Append(" | ").Append(lane.Match)
                .Append(" | ").Append(lane.Mismatch).Append(" | ").Append(lane.OurError).Append(" | ").Append(lane.SdkError)
                .Append(" | ").Append(lane.BothReject).Append(" | ").Append(lane.Unavailable).Append(" | ")
                .Append(lane.MatchRate is double rate ? (rate * 100).ToString("0.0", CultureInfo.InvariantCulture) + "%" : "n/a")
                .AppendLine(" |");
        }

        var classes = report.OpenXmlLanes!.SelectMany(lane => lane.MismatchClasses.Select(item => (Lane: lane.Lane, Class: item.Key, Files: item.Value)))
            .Concat(report.OpenXmlLanes!.SelectMany(lane => lane.OurExceptions.Select(item => (Lane: lane.Lane, Class: "our-error " + item.Key, Files: item.Value))))
            .OrderByDescending(item => item.Files).ThenBy(item => item.Lane, StringComparer.Ordinal).ThenBy(item => item.Class, StringComparer.Ordinal)
            .ToArray();
        text.AppendLine().AppendLine("### Difference classes").AppendLine();
        if (classes.Length == 0) {
            text.AppendLine("No lane produced a mismatch or an error on OfficeIMO's side.");
        } else {
            text.AppendLine("| Lane | Class | Files |");
            text.AppendLine("| --- | --- | ---: |");
            foreach ((string lane, string name, int count) in classes) {
                text.Append("| ").Append(lane).Append(" | ").Append(E(name)).Append(" | ").Append(count).AppendLine(" |");
            }
        }

        foreach (CorpusOpenXmlLaneSummary lane in report.OpenXmlLanes!.Where(lane => lane.Streamed != null)) {
            text.AppendLine().Append("### Streamed coverage: ").AppendLine(lane.Lane).AppendLine();
            text.Append("The streamed pass read ").Append(lane.Streamed).Append(" of ").Append(lane.Files)
                .AppendLine(" files itself; the others fell back to the model.").AppendLine();
            if (lane.StreamedDeclineReasons.Count > 0) {
                text.AppendLine("| Decline reason | Files |");
                text.AppendLine("| --- | ---: |");
                foreach ((string reason, int count) in lane.StreamedDeclineReasons) {
                    text.Append("| ").Append(E(reason)).Append(" | ").Append(count).AppendLine(" |");
                }
            }
        }

        var rows = report.Files.Where(file => file.OpenXmlEvidence != null)
            .SelectMany(file => file.OpenXmlEvidence!.Lanes
                .Where(lane => lane.Outcome is CorpusOpenXmlOutcomes.Mismatch or CorpusOpenXmlOutcomes.OurError)
                .Select(lane => (File: file, Lane: lane)))
            .ToArray();
        text.AppendLine().AppendLine("### Files with differences").AppendLine();
        if (rows.Length == 0) {
            text.AppendLine("None.").AppendLine();
            return;
        }
        text.AppendLine("| Source | Lane | Outcome | First difference |");
        text.AppendLine("| --- | --- | --- | --- |");
        foreach ((CorpusFileRecord file, CorpusOpenXmlLane lane) in rows.Take(MaxDifferenceRows)) {
            text.Append("| ").Append(E(file.SourceName ?? ShortHash(file.Sha256))).Append(" | ").Append(lane.Name)
                .Append(" | ").Append(lane.Outcome).Append(" | ").Append(E(DescribeDifference(lane))).AppendLine(" |");
        }
        if (rows.Length > MaxDifferenceRows) {
            text.AppendLine().Append("The JSON report lists the other ").Append(rows.Length - MaxDifferenceRows).AppendLine(" rows.");
        }
        text.AppendLine();
    }

    private static string DescribeDifference(CorpusOpenXmlLane lane) {
        if (lane.Outcome == CorpusOpenXmlOutcomes.OurError) {
            return (lane.OurException ?? "unknown") + (lane.OurExceptionMessage == null ? string.Empty : ": " + lane.OurExceptionMessage);
        }
        CorpusOpenXmlDifference? first = lane.Differences.FirstOrDefault();
        if (first == null) return string.Join(", ", lane.Classes);
        var description = new StringBuilder(first.Class);
        if (first.Subject != null) description.Append(' ').Append(first.Subject);
        if (first.Index != null) description.Append(" at line ").Append(first.Index);
        if (first.Offset != null) description.Append(", column ").Append(first.Offset);
        if (first.Expected != null || first.Actual != null) {
            description.Append(": SDK '").Append(first.Expected ?? "(none)").Append("', OfficeIMO '").Append(first.Actual ?? "(none)").Append('\'');
        } else if (first.ExpectedLength != null) {
            description.Append(": SDK ").Append(first.ExpectedLength).Append(", OfficeIMO ").Append(first.ActualLength);
        }
        if (lane.DifferenceCount > 1) description.Append(" (").Append(lane.DifferenceCount).Append(" differences)");
        return description.ToString();
    }

    private static string ShortHash(string? value) => string.IsNullOrEmpty(value) ? "unavailable" : value[..Math.Min(16, value.Length)];
    private static string E(string value) {
        var escaped = new StringBuilder(value.Length);
        foreach (Rune rune in value.EnumerateRunes()) {
            UnicodeCategory category = Rune.GetUnicodeCategory(rune);
            if (Rune.IsControl(rune) || category == UnicodeCategory.Format ||
                category == UnicodeCategory.LineSeparator ||
                category == UnicodeCategory.ParagraphSeparator) {
                escaped.Append(' ');
            } else if (Rune.IsPunctuation(rune) || Rune.IsSymbol(rune)) {
                escaped.Append("&#").Append(rune.Value).Append(';');
            } else {
                escaped.Append(rune.ToString());
            }
        }
        return escaped.ToString();
    }
}
