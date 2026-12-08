using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides basic mail merge capabilities by replacing <c>MERGEFIELD</c> fields with supplied values.
    /// </summary>
    public static partial class WordMailMerge {
        private static readonly Regex ConditionalBlockMarkerRegex = new Regex(
            @"^\s*\{\{\s*(?<kind>[#/])\s*(?<name>[A-Za-z0-9_.-]+)\s*\}\}\s*$",
            RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static readonly Regex RepeatingBlockMarkerRegex = new Regex(
            @"^\s*\{\{\s*(?<kind>#each|/each)\s+(?<name>[A-Za-z0-9_.-]+)\s*\}\}\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        /// <summary>
        /// Replaces all MERGEFIELD fields in the given document with provided values and evaluates <c>IF</c>,
        /// <c>MERGEREC</c> and <c>MERGESEQ</c> fields.
        /// </summary>
        /// <param name="document">Document to update.</param>
        /// <param name="values">Dictionary with field names and values.</param>
        /// <param name="removeFields">Determines whether the field codes are removed after replacement.</param>
        /// <remarks>The values are a single record, so fields after a <c>NEXT</c> field are left blank. Use
        /// <see cref="ExecuteBatch"/> to merge several records.</remarks>
        public static void Execute(WordDocument document, IDictionary<string, string> values, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(values);

            MergeOutput(document, MergeRecordContext.ForValues(values), removeFields, null);
        }

        /// <summary>Replaces MERGEFIELD values, evaluates <c>IF</c> fields and returns per-occurrence missing-value and formatting diagnostics.</summary>
        /// <remarks>The values are a single record, so fields after a <c>NEXT</c> field are left blank.
        /// <see cref="WordMailMergeExecutionReport.RecordSkipped"/> tells whether a <c>SKIPIF</c> condition held.</remarks>
        public static WordMailMergeExecutionReport ExecuteWithReport(WordDocument document, IDictionary<string, string> values, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(values);

            var results = new List<WordMailMergeFieldResult>();
            MergeRecordContext context = MergeRecordContext.ForValues(values);
            MergeOutput(document, context, removeFields, results);
            return new WordMailMergeExecutionReport(results, context.Skipped);
        }

        /// <summary>
        /// Creates merged documents from a template file, one per record unless the template moves to later records.
        /// </summary>
        /// <param name="templatePath">Path to the source template document.</param>
        /// <param name="records">Value sets used to generate output documents.</param>
        /// <param name="outputPathFactory">Function that returns an output path from the zero-based index and values of
        /// the first record an output merges.</param>
        /// <param name="removeFields">Determines whether field codes are removed after replacement.</param>
        /// <returns>Output document paths in generation order.</returns>
        /// <remarks>Like Word, a <c>NEXT</c> field merges the rest of the same output from the next record, and
        /// <c>NEXTIF</c> does so when its comparison holds, which fills label and directory layouts. When a
        /// <c>SKIPIF</c> comparison holds, the output is discarded and merging continues with the following record.
        /// Records are requested as the merge reaches them and each output is written before the next one starts. A
        /// destination that refers to the template or an earlier output is rejected before it is written. Previously
        /// written outputs remain on failure.</remarks>
        public static IReadOnlyList<string> ExecuteBatch(string templatePath, IEnumerable<IDictionary<string, string>> records, Func<int, IDictionary<string, string>, string> outputPathFactory, bool removeFields = true) {
            var outputPaths = new List<string>();
            ExecuteBatchCore(templatePath, records, outputPathFactory, removeFields, outputPaths, items: null, skippedRecords: null);
            return outputPaths;
        }

        /// <summary>Creates merged documents like <see cref="ExecuteBatch"/> and returns each output with its per-field execution report.</summary>
        /// <remarks>A destination that refers to the template or an earlier output is rejected before it is written.
        /// Previously written outputs remain on failure.</remarks>
        public static WordMailMergeBatchResult ExecuteBatchWithReport(string templatePath, IEnumerable<IDictionary<string, string>> records, Func<int, IDictionary<string, string>, string> outputPathFactory, bool removeFields = true) {
            var items = new List<WordMailMergeBatchItemResult>();
            var skippedRecords = new List<int>();
            ExecuteBatchCore(templatePath, records, outputPathFactory, removeFields, outputPaths: null, items, skippedRecords);
            return new WordMailMergeBatchResult(items, skippedRecords);
        }

        /// <summary>
        /// Runs a batch merge. Field results are collected only when <paramref name="items"/> is supplied, and records
        /// are released once no later output reads them.
        /// </summary>
        private static void ExecuteBatchCore(string templatePath, IEnumerable<IDictionary<string, string>> records,
            Func<int, IDictionary<string, string>, string> outputPathFactory, bool removeFields,
            List<string>? outputPaths, List<WordMailMergeBatchItemResult>? items, List<int>? skippedRecords) {
            string fullTemplatePath = ResolveBatchTemplatePath(templatePath, records, outputPathFactory);
            var destinations = new BatchDestinations(fullTemplatePath);
            using var source = new MergeRecordSource(records, nameof(records));
            int index = 0;
            int merged = 0;
            while (source.TryGet(index, out IDictionary<string, string> first)) {
                List<WordMailMergeFieldResult>? results = items != null ? new List<WordMailMergeFieldResult>() : null;
                MergeRecordContext context = MergeRecordContext.ForOutput(source, index, merged);
                using (WordDocument document = WordDocument.Load(fullTemplatePath)) {
                    MergeOutput(document, context, removeFields, results);
                    if (context.Skipped) {
                        for (int record = index; record <= context.Index && source.TryGet(record, out _); record++) skippedRecords?.Add(record);
                        index = context.Index + 1;
                        source.ReleaseBefore(index);
                        continue;
                    }

                    string outputPath = outputPathFactory(index, first);
                    string fullOutputPath = destinations.Validate(outputPath, index);
                    document.Save(fullOutputPath);
                    destinations.Remember(fullOutputPath, index);
                    outputPaths?.Add(outputPath);
                    items?.Add(new WordMailMergeBatchItemResult(index, context.RecordCount, outputPath, new WordMailMergeExecutionReport(results!, recordSkipped: false)));
                }
                merged += context.RecordCount;
                index += Math.Max(1, context.RecordCount);
                source.ReleaseBefore(index);
            }
        }

        private static string ResolveBatchTemplatePath(
            string templatePath,
            IEnumerable<IDictionary<string, string>> records,
            Func<int, IDictionary<string, string>, string> outputPathFactory) {
            ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
            if (!File.Exists(templatePath)) throw new FileNotFoundException("Template document was not found.", templatePath);
            ArgumentNullException.ThrowIfNull(records);
            ArgumentNullException.ThrowIfNull(outputPathFactory);
            return Path.GetFullPath(templatePath);
        }

        private sealed class BatchDestinations(string templatePath) {
            private readonly Dictionary<string, int> _paths = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficePhysicalFileIdentity, int> _files = new();

            internal string Validate(string outputPath, int index) {
                if (string.IsNullOrWhiteSpace(outputPath)) {
                    throw new InvalidOperationException($"Output path for record {index} cannot be empty.");
                }

                string fullPath = Path.GetFullPath(outputPath);
                if (string.IsNullOrEmpty(Path.GetFileName(fullPath)) || Directory.Exists(fullPath)) {
                    throw new InvalidOperationException($"Output path for record {index} must identify a file.");
                }

                if (string.Equals(templatePath, fullPath, StringComparison.Ordinal)) {
                    throw new InvalidOperationException($"Output path for record {index} refers to the source template.");
                }
                if (_paths.TryGetValue(fullPath, out int previousIndex)) {
                    throw DuplicateDestination(index, previousIndex);
                }

                if (OfficePathIdentity.SupportsPhysicalIdentity &&
                    OfficePathIdentity.TryGetPathMetadata(fullPath, out OfficeFileMetadata destination, allowOpenedNameFallback: true)) {
                    if (OfficePathIdentity.AreIdentitiesEquivalent(
                        OfficePathIdentity.GetMetadata(templatePath, allowOpenedNameFallback: true).Identity, destination.Identity)) {
                        throw new InvalidOperationException($"Output path for record {index} refers to the source template.");
                    }
                    if (_files.TryGetValue(destination.Identity, out previousIndex)) {
                        throw DuplicateDestination(index, previousIndex);
                    }
                }
                return fullPath;
            }

            internal void Remember(string fullPath, int index) {
                _paths.Add(fullPath, index);
                if (OfficePathIdentity.SupportsPhysicalIdentity) {
                    // Saving can create or replace the file, so capture the identity after publication.
                    _files[OfficePathIdentity.GetMetadata(fullPath, allowOpenedNameFallback: true).Identity] = index;
                }
            }

            private static InvalidOperationException DuplicateDestination(int index, int previousIndex) =>
                new InvalidOperationException($"Output path for record {index} refers to the same destination as record {previousIndex}.");
        }

        /// <summary>
        /// Repeats a table row template once for every supplied value set and applies MERGEFIELD replacements in each generated row.
        /// </summary>
        /// <param name="table">Table containing the row template.</param>
        /// <param name="templateRowIndex">Zero-based row index to clone and bind.</param>
        /// <param name="rows">Value sets used to generate rows.</param>
        /// <param name="removeFields">Determines whether field codes are removed after replacement.</param>
        /// <returns>The number of generated rows.</returns>
        public static int ExecuteTableRows(WordTable table, int templateRowIndex, IEnumerable<IDictionary<string, string>> rows, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(table);
            ArgumentNullException.ThrowIfNull(rows);

            var tableRows = table.Rows;
            if (templateRowIndex < 0 || templateRowIndex >= tableRows.Count) {
                throw new ArgumentOutOfRangeException(nameof(templateRowIndex), "Template row index is outside the table row range.");
            }

            var rowValues = rows.ToList();
            OfficeXmlNode templateRow = tableRows[templateRowIndex].Node();
            try {
                foreach (var values in rowValues) {
                    if (values == null) throw new ArgumentException("Rows cannot contain null value dictionaries.", nameof(rows));
                    BindAndInsertRow(templateRow, templateRow, values, removeFields);
                }
                templateRow.Remove();
            } finally {
                table.Document._ownedModel?.MarkChanged();
            }
            return rowValues.Count;
        }

        /// <summary>
        /// Repeats a group template row and its detail row template for each supplied grouped data set.
        /// </summary>
        /// <param name="table">Table containing the group and detail template rows.</param>
        /// <param name="groupTemplateRowIndex">Zero-based row index of the group/header row template.</param>
        /// <param name="detailTemplateRowIndex">Zero-based row index of the detail row template.</param>
        /// <param name="groups">Grouped value sets used to generate group and detail rows.</param>
        /// <param name="removeFields">Determines whether the field codes are removed after replacement.</param>
        /// <returns>Generated group and detail row counts.</returns>
        public static WordMailMergeTableRowGroupResult ExecuteTableRowGroups(WordTable table, int groupTemplateRowIndex, int detailTemplateRowIndex, IEnumerable<WordMailMergeTableRowGroup> groups, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(table);
            ArgumentNullException.ThrowIfNull(groups);

            var tableRows = table.Rows;
            if (groupTemplateRowIndex < 0 || groupTemplateRowIndex >= tableRows.Count) {
                throw new ArgumentOutOfRangeException(nameof(groupTemplateRowIndex), "Group template row index is outside the table row range.");
            }

            if (detailTemplateRowIndex < 0 || detailTemplateRowIndex >= tableRows.Count) {
                throw new ArgumentOutOfRangeException(nameof(detailTemplateRowIndex), "Detail template row index is outside the table row range.");
            }

            if (groupTemplateRowIndex == detailTemplateRowIndex) {
                throw new ArgumentException("Group and detail template rows must be different rows.", nameof(detailTemplateRowIndex));
            }

            var groupList = groups.ToList();
            OfficeXmlNode groupTemplateRow = tableRows[groupTemplateRowIndex].Node();
            OfficeXmlNode detailTemplateRow = tableRows[detailTemplateRowIndex].Node();
            int detailRowCount = 0;

            try {
                foreach (var group in groupList) {
                    if (group == null) throw new ArgumentException("Groups cannot contain null items.", nameof(groups));
                    BindAndInsertRow(groupTemplateRow, groupTemplateRow, group.Values, removeFields);

                    foreach (var rowValues in group.Rows) {
                        if (rowValues == null) throw new ArgumentException("Group rows cannot contain null value dictionaries.", nameof(groups));
                        BindAndInsertRow(detailTemplateRow, groupTemplateRow, rowValues, removeFields);
                        detailRowCount++;
                    }
                }

                detailTemplateRow.Remove();
                groupTemplateRow.Remove();
            } finally {
                table.Document._ownedModel?.MarkChanged();
            }
            return new WordMailMergeTableRowGroupResult(groupList.Count, detailRowCount);
        }

        private static void BindAndInsertRow(OfficeXmlNode source, OfficeXmlNode before, IDictionary<string, string> values, bool removeFields) {
            OfficeXmlNode clone = source.Clone();
            WordTable.CopyGridNormalizationState(source, clone);
            ReplaceMergeFields(clone, values, removeFields);
            before.Parent.InsertBefore(clone, before);
        }

        /// <summary>
        /// Repeats block-level template regions delimited by marker paragraphs such as <c>{{#each Items}}</c> and <c>{{/each Items}}</c>.
        /// </summary>
        /// <param name="document">Document containing repeated block marker paragraphs.</param>
        /// <param name="regions">Repeated region rows keyed by marker name.</param>
        /// <param name="removeFields">Determines whether field codes are removed after replacement.</param>
        /// <returns>The number of generated region instances.</returns>
        public static int ExecuteRepeatingBlocks(WordDocument document, IDictionary<string, IEnumerable<IDictionary<string, string>>> regions, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(regions);

            return ExecuteRepeatingBlockRegions(document, ConvertFlatRegions(regions), removeFields);
        }

        /// <summary>
        /// Repeats block-level template regions with nested data, using marker paragraphs such as <c>{{#each Items}}</c> and <c>{{/each Items}}</c>.
        /// </summary>
        /// <param name="document">Document containing repeated block marker paragraphs.</param>
        /// <param name="regions">Repeated region rows keyed by marker name.</param>
        /// <param name="removeFields">Determines whether field codes are removed after replacement.</param>
        /// <returns>The number of generated region instances, including nested instances.</returns>
        public static int ExecuteRepeatingBlockRegions(WordDocument document, IDictionary<string, IEnumerable<WordMailMergeBlockData>> regions, bool removeFields = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(regions);

            int generated = 0;
            foreach (var root in WordTemplateStories.EditRoots(document)) {
                generated += ExecuteRepeatingBlocks(root, regions, removeFields);
            }

            return generated;
        }

        /// <summary>
        /// Includes or removes conditional template blocks delimited by marker paragraphs such as <c>{{#ShowDiscount}}</c> and <c>{{/ShowDiscount}}</c>.
        /// </summary>
        /// <param name="document">Document containing conditional marker paragraphs.</param>
        /// <param name="conditions">Condition values keyed by marker name.</param>
        /// <param name="removeMarkers">When true, matched marker paragraphs are removed from included blocks.</param>
        /// <returns>The number of conditional blocks processed.</returns>
        public static int ExecuteConditionalBlocks(WordDocument document, IDictionary<string, bool> conditions, bool removeMarkers = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(conditions);

            var conditionLookup = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, bool> condition in conditions) {
                if (!string.IsNullOrWhiteSpace(condition.Key)) {
                    conditionLookup[condition.Key] = condition.Value;
                }
            }

            int processed = 0;
            foreach (var root in WordTemplateStories.EditRoots(document)) {
                processed += ExecuteConditionalBlocks(root, conditionLookup, removeMarkers);
            }

            return processed;
        }

        /// <summary>
        /// Inspects a Word mail-merge template and optionally validates that merge fields and conditional blocks have supplied values.
        /// </summary>
        /// <param name="document">Document to inspect.</param>
        /// <param name="mergeFieldNames">Optional supplied MERGEFIELD names. When provided, missing fields are reported as issues.</param>
        /// <param name="conditionNames">Optional supplied conditional block names. When provided, missing conditions are reported as issues.</param>
        /// <param name="repeatingBlockNames">Optional supplied repeated block names. When provided, missing repeated block rows are reported as issues.</param>
        public static WordMailMergeTemplateInspection InspectTemplate(WordDocument document, IEnumerable<string>? mergeFieldNames = null, IEnumerable<string>? conditionNames = null, IEnumerable<string>? repeatingBlockNames = null) {
            ArgumentNullException.ThrowIfNull(document);

            var issues = new List<WordMailMergeTemplateIssue>();
            var mergeFields = new List<string>();
            var conditionalNames = new List<string>();
            var repeatingNames = new List<string>();

            foreach (var root in WordTemplateStories.Roots(document)) {
                mergeFields.AddRange(EnumerateMergeFieldNames(root));
                issues.AddRange(EnumerateMalformedMergeFieldIssues(root));
                issues.AddRange(EnumerateUnsupportedMergeFieldFormattingIssues(root));
                var conditionalInspection = InspectConditionalBlocks(root);
                conditionalNames.AddRange(conditionalInspection.Names);
                issues.AddRange(conditionalInspection.Issues);
                var repeatingInspection = InspectRepeatingBlocks(root);
                repeatingNames.AddRange(repeatingInspection.Names);
                issues.AddRange(repeatingInspection.Issues);
            }

            var suppliedMergeFields = mergeFieldNames == null
                ? null
                : new HashSet<string>(mergeFieldNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (suppliedMergeFields != null) {
                foreach (string fieldName in mergeFields.Distinct(StringComparer.OrdinalIgnoreCase)) {
                    if (!suppliedMergeFields.Contains(fieldName)) {
                        issues.Add(new WordMailMergeTemplateIssue(
                            WordMailMergeTemplateIssueKind.MissingMergeFieldValue,
                            fieldName,
                            $"Merge field '{fieldName}' was not supplied."));
                    }
                }
            }

            var suppliedConditions = conditionNames == null
                ? null
                : new HashSet<string>(conditionNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (suppliedConditions != null) {
                foreach (string conditionName in conditionalNames.Distinct(StringComparer.OrdinalIgnoreCase)) {
                    if (!suppliedConditions.Contains(conditionName)) {
                        issues.Add(new WordMailMergeTemplateIssue(
                            WordMailMergeTemplateIssueKind.MissingConditionalValue,
                            conditionName,
                            $"Conditional block '{conditionName}' was not supplied."));
                    }
                }
            }

            var suppliedRepeatingBlocks = repeatingBlockNames == null
                ? null
                : new HashSet<string>(repeatingBlockNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (suppliedRepeatingBlocks != null) {
                foreach (string repeatingName in repeatingNames.Distinct(StringComparer.OrdinalIgnoreCase)) {
                    if (!suppliedRepeatingBlocks.Contains(repeatingName)) {
                        issues.Add(new WordMailMergeTemplateIssue(
                            WordMailMergeTemplateIssueKind.MissingRepeatingBlockData,
                            repeatingName,
                            $"Repeating block '{repeatingName}' was not supplied."));
                    }
                }
            }

            return new WordMailMergeTemplateInspection(mergeFields, conditionalNames, repeatingNames, issues);
        }

        /// <summary>
        /// Inspects a Word mail-merge template and returns a CI-friendly preflight report with capability checks and diagnostics.
        /// </summary>
        /// <param name="document">Document to inspect.</param>
        /// <param name="mergeFieldNames">Optional supplied MERGEFIELD names. When provided, missing fields are reported as issues.</param>
        /// <param name="conditionNames">Optional supplied conditional block names. When provided, missing conditions are reported as issues.</param>
        /// <param name="repeatingBlockNames">Optional supplied repeated block names. When provided, missing repeated block rows are reported as issues.</param>
        public static WordTemplatePreflightReport PreflightTemplate(WordDocument document, IEnumerable<string>? mergeFieldNames = null, IEnumerable<string>? conditionNames = null, IEnumerable<string>? repeatingBlockNames = null) {
            return WordTemplatePreflightReport.FromInspection(InspectTemplate(document, mergeFieldNames, conditionNames, repeatingBlockNames));
        }

        /// <summary>
        /// Validates a Word mail-merge template against supplied merge-field and conditional-block names.
        /// </summary>
        /// <param name="document">Document to validate.</param>
        /// <param name="mergeFieldNames">Supplied MERGEFIELD names.</param>
        /// <param name="conditionNames">Supplied conditional block names.</param>
        public static WordMailMergeTemplateInspection ValidateTemplate(WordDocument document, IEnumerable<string> mergeFieldNames, IEnumerable<string> conditionNames) {
            ArgumentNullException.ThrowIfNull(mergeFieldNames);
            ArgumentNullException.ThrowIfNull(conditionNames);

            return InspectTemplate(document, mergeFieldNames, conditionNames);
        }

        /// <summary>
        /// Validates a Word mail-merge template against supplied merge-field, conditional-block, and repeated-block names.
        /// </summary>
        /// <param name="document">Document to validate.</param>
        /// <param name="mergeFieldNames">Supplied MERGEFIELD names.</param>
        /// <param name="conditionNames">Supplied conditional block names.</param>
        /// <param name="repeatingBlockNames">Supplied repeated block names.</param>
        public static WordMailMergeTemplateInspection ValidateTemplate(WordDocument document, IEnumerable<string> mergeFieldNames, IEnumerable<string> conditionNames, IEnumerable<string> repeatingBlockNames) {
            ArgumentNullException.ThrowIfNull(mergeFieldNames);
            ArgumentNullException.ThrowIfNull(conditionNames);
            ArgumentNullException.ThrowIfNull(repeatingBlockNames);

            return InspectTemplate(document, mergeFieldNames, conditionNames, repeatingBlockNames);
        }

        /// <summary>
        /// Updates visible text in bound content controls from their backing Custom XML values.
        /// </summary>
        /// <param name="document">Document containing bound content controls.</param>
        public static WordContentControlDataBindingResult RefreshContentControlDataBindings(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);

            return ExecuteContentControlDataBindingsCore(document, values: null, updateCustomXml: false);
        }

        /// <summary>
        /// Fills bound content controls from supplied values and, when possible, updates the backing Custom XML node.
        /// </summary>
        /// <param name="document">Document containing bound content controls.</param>
        /// <param name="values">Values keyed by content-control alias, tag, XPath, or <c>storeItemId|XPath</c>.</param>
        /// <param name="updateCustomXml">When true, matching backing Custom XML nodes are updated with supplied values.</param>
        public static WordContentControlDataBindingResult ExecuteContentControlDataBindings(WordDocument document, IDictionary<string, string> values, bool updateCustomXml = true) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(values);

            return ExecuteContentControlDataBindingsCore(document, values, updateCustomXml);
        }

    }
}
