using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private const int LcsCellLimit = 1_000_000;
        private const int MaxComparisonAlignmentWindow = 256;
        private const long MaxComparisonTextWorkUnits = 64_000_000;
        private const long MaxComparisonDisclosureWorkUnits = 64_000_000;
        private const int MaxBoundedTextSimilaritySamples = 64;
        private const int MaxBoundedTextSimilarityAnchors = 8;
        private const int BoundedTextSimilarityAnchorLength = 8;
        private const int BodyPartOrderBase = 0;
        private const int HeaderPartOrderBase = 1_000_000;
        private const int FooterPartOrderBase = 2_000_000;
        private const int FootnotePartOrderBase = 3_000_000;
        private const int EndnotePartOrderBase = 4_000_000;
        private const int RelatedPartOrderStride = 100_000;
        private const string BodyPartKey = "body";
        private const string HeaderPartKeyPrefix = "header:";
        private const string FooterPartKeyPrefix = "footer:";
        private const string FootnotePartKeyPrefix = "footnote:";
        private const string EndnotePartKeyPrefix = "endnote:";
        private const string TableRowSeparator = "\n";
        private const string CellParagraphSeparator = "[ParagraphBreak]";

#pragma warning disable RS0026 // A file path or a loaded document in the first position keeps the two overloads unambiguous.
        /// <summary>
        /// Compares two documents and returns what changed. When <paramref name="outputPath"/> is given, it also writes a
        /// document showing the differences: by default a copy of the modified document with tracked changes, like Word's Compare.
        /// </summary>
        /// <param name="sourcePath">Path to the original document.</param>
        /// <param name="targetPath">Path to the modified document.</param>
        /// <param name="outputPath">Optional path for the output document; it must differ from both inputs.</param>
        /// <param name="options">What to compare and what to write. Null selects defaults; supplied settings are not modified.</param>
        /// <returns>The differences, which can also be written as JSON, Markdown or text with <see cref="WordComparisonReportWriter"/>.</returns>
        public static WordComparisonResult Compare(string sourcePath, string targetPath, string? outputPath = null, WordComparisonOptions? options = null) {
            if (string.IsNullOrEmpty(sourcePath)) throw new ArgumentNullException(nameof(sourcePath));
            if (string.IsNullOrEmpty(targetPath)) throw new ArgumentNullException(nameof(targetPath));
            if (outputPath != null) ValidateOutputPath(sourcePath, targetPath, outputPath);

            using WordDocument source = WordDocument.Load(sourcePath, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using WordDocument target = WordDocument.Load(targetPath, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            return CompareCore(source, target, sourcePath, targetPath, outputPath, options);
        }

        /// <summary>
        /// Compares two loaded documents, including unsaved edits, without saving, reopening or disposing either of them.
        /// When <paramref name="outputPath"/> is given, it also writes a document showing the differences.
        /// </summary>
        /// <param name="source">Caller-owned original document, already authenticated if encrypted.</param>
        /// <param name="target">Caller-owned modified document, already authenticated if encrypted.</param>
        /// <param name="outputPath">Optional path for the output document; it must differ from both documents' files.</param>
        /// <param name="options">What to compare and what to write. Null selects defaults; supplied settings are not modified.</param>
        /// <returns>The differences, which can also be written as JSON, Markdown or text with <see cref="WordComparisonReportWriter"/>.</returns>
        /// <remarks>Tracked-changes output clones the live target package in memory. Only the requested output is written; authenticated inputs are not staged as plaintext files.</remarks>
        public static WordComparisonResult Compare(WordDocument source, WordDocument target, string? outputPath = null, WordComparisonOptions? options = null) {
            ArgumentNullException.ThrowIfNull(source);
            ArgumentNullException.ThrowIfNull(target);
            if (outputPath != null) ValidateOutputPath(source.FilePath, target.FilePath, outputPath);
            return CompareCore(source, target, source.FilePath ?? "source", target.FilePath ?? "target", outputPath, options);
        }

#pragma warning restore RS0026

        private static WordComparisonResult CompareCore(WordDocument source, WordDocument target, string sourceLabel, string targetLabel,
            string? outputPath, WordComparisonOptions? options) {
            options ??= new WordComparisonOptions();
            EnsureParagraphLimit(source, "original", options);
            EnsureParagraphLimit(target, "modified", options);
            // The output shows property fields as a saved file does, so the comparison has to read them the same way.
            using WordDocument? filledSource = source.CreateSnapshotWithPropertyFields();
            using WordDocument? filledTarget = target.CreateSnapshotWithPropertyFields();
            source = filledSource ?? source;
            target = filledTarget ?? target;
            WordComparisonResult result = CompareStructureCore(source, target, sourceLabel, targetLabel, options);
            if (outputPath == null) return result;
            if (options.OutputMode != WordComparisonOutputMode.TrackedChanges || !(source.HasTrackedRevisions() || target.HasTrackedRevisions())) {
                WriteOutputDocument(source, target, outputPath, result, options);
                return result;
            }

            // Like Word's compare, the tracked-changes document compares the two documents as if their own tracked changes
            // were accepted, so every revision in it is one of this comparison's. The result still reports both as loaded.
            using WordDocument acceptedSource = source.CreateWritableSnapshot();
            using WordDocument acceptedTarget = target.CreateWritableSnapshot();
            acceptedSource.AcceptRevisions();
            acceptedTarget.AcceptRevisions();
            WordComparisonResult accepted = CompareStructureCore(acceptedSource, acceptedTarget, sourceLabel, targetLabel, options);
            WriteOutputDocument(acceptedSource, acceptedTarget, outputPath, accepted, options);
            foreach (WordComparisonLimitation limitation in accepted.Limitations) {
                result.MergeLimitation(limitation);
            }
            // Findings of the documents as loaded that the redline never tracks; whether a hyperlink was tracked is known
            // only for the accepted copies, so their hyperlink findings stand.
            AddReportOnlyFindingsLimitation(result, result.Findings.Where(finding => ShouldTrackFinding(finding, options) &&
                (IsReviewFinding(finding) || finding.Scope is WordComparisonScope.Field or WordComparisonScope.Bookmark or WordComparisonScope.List)));

            return result;
        }

        private static void EnsureParagraphLimit(WordDocument document, string role, WordComparisonOptions options) {
            int limit = options.MaxParagraphs;
            if (limit < 1) throw new ArgumentOutOfRangeException(nameof(options), limit, "WordComparisonOptions.MaxParagraphs must be positive.");
            if (BodyOf(WordPackageView.For(document).Main).Descendants(W, "p").Skip(limit).Any()) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Word, nameof(WordComparisonOptions.MaxParagraphs), limit, message: "The " + role + " document has more than " +
                    limit.ToString("N0", System.Globalization.CultureInfo.InvariantCulture) +
                    " paragraphs, the comparison limit set by WordComparisonOptions.MaxParagraphs.");
            }
        }

        private static WordComparisonResult CompareStructureCore(
            WordDocument sourceDocument,
            WordDocument targetDocument,
            string sourceLabel,
            string targetLabel,
            WordComparisonOptions options) {

            // Analysis doesn't change either document, so each table's style state is built once for the comparison.
            using IDisposable formattingScope = WordRunFormatting.BeginConversionScope();
            WordPackageView source = WordPackageView.For(sourceDocument);
            WordPackageView target = WordPackageView.For(targetDocument);
            WordComparisonResult result = new(sourceLabel, targetLabel);
            var numberingStyleCatalogs = new ParagraphNumberingStyleCatalogCache();
            AnalyzeKnownComparisonLimitations(
                source,
                target,
                result,
                options,
                new ComparisonWorkBudget(MaxComparisonDisclosureWorkUnits));
            var comparisonWorkBudget = new ComparisonWorkBudget(MaxComparisonTextWorkUnits);
            AnalyzeParagraphs(source, target, result, options, comparisonWorkBudget);
            if (options.CompareFields) {
                AnalyzeFields(sourceDocument, targetDocument, result, options);
            }

            if (options.CompareContentControls) {
                AnalyzeContentControls(source, target, result, options);
            }

            if (options.CompareBookmarks) {
                AnalyzeBookmarks(source, target, result, options);
            }

            if (options.CompareHyperlinks) {
                AnalyzeHyperlinks(source, target, result, options);
            }

            if (options.CompareLists) {
                AnalyzeLists(source, target, result, options, numberingStyleCatalogs);
            }

            if (options.CompareComments) {
                AnalyzeComments(sourceDocument, targetDocument, result, options);
            }

            if (options.CompareRevisions) {
                AnalyzeRevisions(sourceDocument, targetDocument, result, options);
            }

            AnalyzeTables(source, target, result, options, comparisonWorkBudget);
            TableDescendantOrders.Remove(result);
            if (options.CompareImages) {
                AnalyzeImages(source, target, result);
            }

            if (options.CompareShapes) {
                AnalyzeShapes(source, target, result, options);
            }

            if (options.CompareBlockOrder) {
                AnalyzeBlockOrder(source, target, result, options);
            }

            ApplyScopeFilters(result, options);
            result.SortFindingsByDocumentOrder();
            return result;
        }

        private static void ApplyScopeFilters(WordComparisonResult result, WordComparisonOptions options) {
            bool hasIncludedScopes = options.IncludedScopes != null && options.IncludedScopes.Count > 0;
            bool hasExcludedScopes = options.ExcludedScopes != null && options.ExcludedScopes.Count > 0;
            if (!hasIncludedScopes && !hasExcludedScopes) {
                return;
            }

            result.KeepPlacements();
            result.RemoveWhere(finding =>
                (hasIncludedScopes && !options.IncludedScopes!.Contains(finding.Scope)) ||
                (hasExcludedScopes && options.ExcludedScopes!.Contains(finding.Scope)));
        }

        private static void AnalyzeTables(
            WordPackageView source,
            WordPackageView target,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            List<TableSnapshot> sourceTables = GetTableSnapshots(source, options);
            List<TableSnapshot> targetTables = GetTableSnapshots(target, options);
            IReadOnlyList<MatchedIndexPair> matchedTables = FindMatchingIndexes(
                sourceTables.Select(table => table.MatchKey).ToList(),
                targetTables.Select(table => table.MatchKey).ToList(),
                StringComparer.Ordinal);

            int sourceStart = 0;
            int targetStart = 0;

            foreach (MatchedIndexPair match in matchedTables) {
                AddTableRangeFindings(sourceTables, targetTables, sourceStart, match.SourceIndex, targetStart, match.TargetIndex, result, options, comparisonWorkBudget);
                TableSnapshot sourceTable = sourceTables[match.SourceIndex];
                TableSnapshot targetTable = targetTables[match.TargetIndex];
                List<OfficeXmlNode> sourceTableRows = TableRows(sourceTable.Table);
                List<OfficeXmlNode> targetTableRows = TableRows(targetTable.Table);
                for (int row = 0; row < Math.Min(sourceTableRows.Count, targetTableRows.Count); row++) {
                    AnalyzeMatchedRowFormatting(sourceTableRows[row], targetTableRows[row], sourceTable.Part, targetTable.Part, match.TargetIndex, targetTable.DocumentOrder, row, result, options);
                }
                sourceStart = match.SourceIndex + 1;
                targetStart = match.TargetIndex + 1;
            }

            AddTableRangeFindings(sourceTables, targetTables, sourceStart, sourceTables.Count, targetStart, targetTables.Count, result, options, comparisonWorkBudget);
        }

        private static void AddTableRangeFindings(
            IReadOnlyList<TableSnapshot> sourceTables,
            IReadOnlyList<TableSnapshot> targetTables,
            int sourceStart,
            int sourceEnd,
            int targetStart,
            int targetEnd,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            int sourceIndex = sourceStart;
            int targetIndex = targetStart;

            while (sourceIndex < sourceEnd && targetIndex < targetEnd) {
                if (targetEnd - targetIndex > sourceEnd - sourceIndex &&
                    targetIndex + 1 < targetEnd &&
                    GetTableSimilarity(sourceTables[sourceIndex], targetTables[targetIndex + 1], comparisonWorkBudget) >
                    Math.Max(MinimumTableAlignmentSimilarity, GetTableSimilarity(sourceTables[sourceIndex], targetTables[targetIndex], comparisonWorkBudget))) {
                    AddInsertedTableFinding(targetTables, targetIndex, result);
                    targetIndex++;
                    continue;
                }

                if (sourceEnd - sourceIndex > targetEnd - targetIndex &&
                    sourceIndex + 1 < sourceEnd &&
                    GetTableSimilarity(sourceTables[sourceIndex + 1], targetTables[targetIndex], comparisonWorkBudget) >
                    GetTableSimilarity(sourceTables[sourceIndex], targetTables[targetIndex], comparisonWorkBudget)) {
                    AddDeletedTableFinding(sourceTables, sourceIndex, result);
                    sourceIndex++;
                    continue;
                }

                // Row revisions cannot move a table into or out of a cell.
                if (!string.Equals(sourceTables[sourceIndex].PartKey, targetTables[targetIndex].PartKey, StringComparison.Ordinal) ||
                    IsNestedTable(sourceTables[sourceIndex].Table) != IsNestedTable(targetTables[targetIndex].Table)) {
                    AddDeletedTableFinding(sourceTables, sourceIndex, result);
                    AddInsertedTableFinding(targetTables, targetIndex, result);
                    sourceIndex++;
                    targetIndex++;
                    continue;
                }

                result.ModifiedTableSources[targetIndex] = sourceIndex;
                AnalyzeTable(sourceTables[sourceIndex], targetTables[targetIndex], targetIndex, targetTables[targetIndex].DocumentOrder, result, options, comparisonWorkBudget);
                sourceIndex++;
                targetIndex++;
            }

            while (targetIndex < targetEnd) {
                AddInsertedTableFinding(targetTables, targetIndex, result);
                targetIndex++;
            }

            while (sourceIndex < sourceEnd) {
                AddDeletedTableFinding(sourceTables, sourceIndex, result);
                sourceIndex++;
            }
        }

        private static void AddInsertedTableFinding(IReadOnlyList<TableSnapshot> targetTables, int tableIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.Table,
                WordComparisonChangeKind.Inserted,
                TableLocation(tableIndex),
                null,
                tableIndex,
                null,
                targetTables[tableIndex].Text,
                "Table inserted."),
                targetTables[tableIndex].DocumentOrder);
        }

        private static void AddDeletedTableFinding(IReadOnlyList<TableSnapshot> sourceTables, int tableIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.Table,
                WordComparisonChangeKind.Deleted,
                TableLocation(tableIndex),
                tableIndex,
                null,
                sourceTables[tableIndex].Text,
                null,
                "Table deleted."),
                sourceTables[tableIndex].DocumentOrder);
        }

        private static void AnalyzeTable(
            TableSnapshot source,
            TableSnapshot target,
            int tableIndex,
            int tableDocumentOrder,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            List<OfficeXmlNode> sourceRows = TableRows(source.Table);
            List<OfficeXmlNode> targetRows = TableRows(target.Table);
            List<string> sourceRowComparisonTexts = sourceRows
                .Select(row => NormalizeComparisonText(GetRowText(row), options))
                .ToList();
            List<string> targetRowComparisonTexts = targetRows
                .Select(row => NormalizeComparisonText(GetRowText(row), options))
                .ToList();
            IReadOnlyList<MatchedIndexPair> matchedRows = FindMatchingIndexes(
                sourceRows.Select(row => GetRowMatchKey(row, source.Part, options)).ToList(),
                targetRows.Select(row => GetRowMatchKey(row, target.Part, options)).ToList(),
                StringComparer.Ordinal);

            int sourceStart = 0;
            int targetStart = 0;

            foreach (MatchedIndexPair match in matchedRows) {
                AddTableRowRangeFindings(sourceRows, targetRows, sourceRowComparisonTexts, targetRowComparisonTexts, source.Part, target.Part, tableIndex, tableDocumentOrder, sourceStart, match.SourceIndex, targetStart, match.TargetIndex, result, options, comparisonWorkBudget);
                AnalyzeMatchedRowFormatting(sourceRows[match.SourceIndex], targetRows[match.TargetIndex], source.Part, target.Part, tableIndex, tableDocumentOrder, match.TargetIndex, result, options);
                sourceStart = match.SourceIndex + 1;
                targetStart = match.TargetIndex + 1;
            }

            AddTableRowRangeFindings(sourceRows, targetRows, sourceRowComparisonTexts, targetRowComparisonTexts, source.Part, target.Part, tableIndex, tableDocumentOrder, sourceStart, sourceRows.Count, targetStart, targetRows.Count, result, options, comparisonWorkBudget);
        }

        private static void AddTableRowRangeFindings(
            IReadOnlyList<OfficeXmlNode> sourceRows,
            IReadOnlyList<OfficeXmlNode> targetRows,
            IReadOnlyList<string> sourceRowComparisonTexts,
            IReadOnlyList<string> targetRowComparisonTexts,
            WordPartView? sourcePart,
            WordPartView? targetPart,
            int tableIndex,
            int tableDocumentOrder,
            int sourceStart,
            int sourceEnd,
            int targetStart,
            int targetEnd,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            int sourceIndex = sourceStart;
            int targetIndex = targetStart;
            int firstDetail = -1;
            // A merged heading followed by a wider detail row can survive the removal of
            // introductory rows. Let the usual text matching choose between similar sections.
            if (sourceEnd - sourceStart > targetEnd - targetStart && targetStart + 1 < targetEnd &&
                HasDescendant(targetRows[targetStart], W, "gridSpan") &&
                GetWordOnlySimilarity(sourceRowComparisonTexts[sourceStart], targetRowComparisonTexts[targetStart]) == 0) {
                int columns = RowCells(targetRows[targetStart + 1]).Count;
                if (columns > RowCells(targetRows[targetStart]).Count) {
                    for (int row = sourceStart; row + 1 < sourceEnd; row++) {
                        if (RowCells(sourceRows[row + 1]).Count != columns) continue;
                        if (row > sourceStart && RowCells(sourceRows[row]).Count == 1 && HasDescendant(sourceRows[row], W, "gridSpan")) {
                            firstDetail = row + 1;
                            while (sourceIndex < row) {
                                AddDeletedTableRowFinding(sourceRows, tableIndex, tableDocumentOrder, sourceIndex, targetIndex, result);
                                sourceIndex++;
                            }
                        }
                        break;
                    }
                }
            }

            while (sourceIndex < sourceEnd && targetIndex < targetEnd) {
                // Keep parallel edits together when rows retain an unchanged cell.
                bool aligned = sourceEnd - sourceIndex == targetEnd - targetIndex &&
                    ShareCellAtSamePosition(sourceRows[sourceIndex], targetRows[targetIndex], options);
                int betterTargetIndex = FindBetterTargetRowAlignmentIndex(
                    sourceRows[sourceIndex],
                    sourceRowComparisonTexts[sourceIndex],
                    targetRows,
                    targetRowComparisonTexts,
                    targetIndex,
                    targetEnd,
                    comparisonWorkBudget);
                if (betterTargetIndex > targetIndex && (!aligned ||
                    StrongerRowMatch(sourceRowComparisonTexts[sourceIndex], targetRowComparisonTexts[targetIndex], targetRowComparisonTexts[betterTargetIndex]))) {
                    while (targetIndex < betterTargetIndex) {
                        AddInsertedTableRowFinding(targetRows, tableIndex, tableDocumentOrder, targetIndex, result);
                        targetIndex++;
                    }

                    continue;
                }

                int betterSourceIndex = FindBetterSourceRowAlignmentIndex(
                    sourceRows,
                    sourceRowComparisonTexts,
                    sourceIndex,
                    sourceEnd,
                    targetRows[targetIndex],
                    targetRowComparisonTexts[targetIndex],
                    comparisonWorkBudget);
                if (betterSourceIndex > sourceIndex && (!aligned ||
                    StrongerRowMatch(targetRowComparisonTexts[targetIndex], sourceRowComparisonTexts[sourceIndex], sourceRowComparisonTexts[betterSourceIndex])) &&
                    (sourceIndex != firstDetail || !IsBlankRowText(sourceRowComparisonTexts[betterSourceIndex]))) {
                    while (sourceIndex < betterSourceIndex) {
                        AddDeletedTableRowFinding(sourceRows, tableIndex, tableDocumentOrder, sourceIndex, targetIndex, result);
                        sourceIndex++;
                    }

                    continue;
                }

                if (RowCells(sourceRows[sourceIndex]).Count != RowCells(targetRows[targetIndex]).Count &&
                    string.Equals(sourceRowComparisonTexts[sourceIndex], targetRowComparisonTexts[targetIndex], StringComparison.Ordinal)) {
                    AddDeletedTableRowFinding(sourceRows, tableIndex, tableDocumentOrder, sourceIndex, targetIndex, result);
                    AddInsertedTableRowFinding(targetRows, tableIndex, tableDocumentOrder, targetIndex, result);
                    sourceIndex++;
                    targetIndex++;
                    continue;
                }

                AnalyzeTableRow(sourceRows[sourceIndex], targetRows[targetIndex], sourcePart, targetPart, tableIndex, tableDocumentOrder, sourceIndex, targetIndex, result, options, comparisonWorkBudget);
                sourceIndex++;
                targetIndex++;
            }

            while (targetIndex < targetEnd) {
                AddInsertedTableRowFinding(targetRows, tableIndex, tableDocumentOrder, targetIndex, result);
                targetIndex++;
            }

            while (sourceIndex < sourceEnd) {
                AddDeletedTableRowFinding(sourceRows, tableIndex, tableDocumentOrder, sourceIndex, targetIndex, result);
                sourceIndex++;
            }
        }

        // A repeated key can survive a row insertion or deletion. Override a positional
        // match only when the alternative retains most of the row's words.
        private static bool StrongerRowMatch(string row, string current, string alternative) {
            double similarity = GetWordOnlySimilarity(row, alternative);
            return similarity >= 0.75 && similarity > GetWordOnlySimilarity(row, current);
        }

        private static bool ShareCellAtSamePosition(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) {
            List<OfficeXmlNode> left = RowCells(source);
            List<OfficeXmlNode> right = RowCells(target);
            if (left.Count < 2 || left.Count != right.Count) return false;
            for (int i = 0; i < left.Count; i++) {
                string text = GetCellText(left[i]);
                if (!string.IsNullOrWhiteSpace(text) && AreComparisonTextEqual(text, GetCellText(right[i]), options)) return true;
            }
            return false;
        }

        // A few shared characters in a later row or cell are weak evidence of an insertion.
        // Keep a plausible row pairing unless the alternative shares at least a quarter of
        // its text. A row with no match can still move to a compatible grid.
        private const double MinimumTableAlignmentSimilarity = 0.25;

        private static int FindBetterTargetRowAlignmentIndex(
            OfficeXmlNode sourceRow,
            string sourceComparisonText,
            IReadOnlyList<OfficeXmlNode> targetRows,
            IReadOnlyList<string> targetComparisonTexts,
            int targetStart,
            int targetEnd,
            ComparisonWorkBudget comparisonWorkBudget) {
            double currentSimilarity = GetRowSimilarity(sourceRow, sourceComparisonText, targetRows[targetStart], targetComparisonTexts[targetStart], comparisonWorkBudget);
            int bestIndex = targetStart;
            double bestSimilarity = currentSimilarity;

            foreach (int index in SelectBoundedAlignmentCandidates(
                targetStart + 1,
                targetEnd,
                index => GetRowAlignmentPrefilterSimilarity(sourceRow, sourceComparisonText, targetRows[index], targetComparisonTexts[index], comparisonWorkBudget),
                comparisonWorkBudget)) {
                double similarity = GetRowSimilarity(sourceRow, sourceComparisonText, targetRows[index], targetComparisonTexts[index], comparisonWorkBudget);
                if (similarity > bestSimilarity) {
                    bestSimilarity = similarity;
                    bestIndex = index;
                }
            }

            return bestSimilarity > currentSimilarity && (currentSimilarity == 0 || bestSimilarity >= MinimumTableAlignmentSimilarity)
                ? bestIndex : targetStart;
        }

        private static bool IsBlankRowText(string text) => text.All(c => c == '|' || char.IsWhiteSpace(c));

        private static int FindBetterSourceRowAlignmentIndex(
            IReadOnlyList<OfficeXmlNode> sourceRows,
            IReadOnlyList<string> sourceComparisonTexts,
            int sourceStart,
            int sourceEnd,
            OfficeXmlNode targetRow,
            string targetComparisonText,
            ComparisonWorkBudget comparisonWorkBudget) {
            double currentSimilarity = GetRowSimilarity(sourceRows[sourceStart], sourceComparisonTexts[sourceStart], targetRow, targetComparisonText, comparisonWorkBudget);
            int bestIndex = sourceStart;
            double bestSimilarity = currentSimilarity;

            foreach (int index in SelectBoundedAlignmentCandidates(
                sourceStart + 1,
                sourceEnd,
                index => GetRowAlignmentPrefilterSimilarity(sourceRows[index], sourceComparisonTexts[index], targetRow, targetComparisonText, comparisonWorkBudget),
                comparisonWorkBudget)) {
                // Empty cells share separators with every row. Do not shift populated data onto them.
                if (currentSimilarity < MinimumTableAlignmentSimilarity &&
                    IsBlankRowText(sourceComparisonTexts[index]) &&
                    targetComparisonText.Any(char.IsLetterOrDigit)) continue;
                double similarity = GetRowSimilarity(sourceRows[index], sourceComparisonTexts[index], targetRow, targetComparisonText, comparisonWorkBudget);
                if (similarity > bestSimilarity) {
                    bestSimilarity = similarity;
                    bestIndex = index;
                }
            }

            return bestSimilarity > currentSimilarity && (currentSimilarity == 0 || bestSimilarity >= MinimumTableAlignmentSimilarity)
                ? bestIndex : sourceStart;
        }

        private static void AddInsertedTableRowFinding(IReadOnlyList<OfficeXmlNode> targetRows, int tableIndex, int tableDocumentOrder, int rowIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.TableRow,
                WordComparisonChangeKind.Inserted,
                RowLocation(tableIndex, rowIndex),
                null,
                rowIndex,
                null,
                GetRowText(targetRows[rowIndex]),
                "Table row inserted."),
                GetTableChildDocumentOrder(result, tableDocumentOrder, targetRows[rowIndex]));
        }

        private static void AddDeletedTableRowFinding(IReadOnlyList<OfficeXmlNode> sourceRows, int tableIndex, int tableDocumentOrder, int rowIndex, int targetIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.TableRow,
                WordComparisonChangeKind.Deleted,
                RowLocation(tableIndex, rowIndex),
                rowIndex,
                null,
                GetRowText(sourceRows[rowIndex]),
                null,
                "Table row deleted.") { DeletedRowTargetIndex = targetIndex },
                GetTableChildDocumentOrder(result, tableDocumentOrder, sourceRows[rowIndex]));
        }

        private static void AnalyzeTableRow(
            OfficeXmlNode source,
            OfficeXmlNode target,
            WordPartView? sourcePart,
            WordPartView? targetPart,
            int tableIndex,
            int tableDocumentOrder,
            int sourceRowIndex,
            int targetRowIndex,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            List<OfficeXmlNode> sourceCells = RowCells(source);
            List<OfficeXmlNode> targetCells = RowCells(target);
            List<string> sourceCellComparisonTexts = sourceCells
                .Select(cell => NormalizeComparisonText(GetCellText(cell), options))
                .ToList();
            List<string> targetCellComparisonTexts = targetCells
                .Select(cell => NormalizeComparisonText(GetCellText(cell), options))
                .ToList();
            IReadOnlyList<MatchedIndexPair> matchedCells = FindMatchingIndexes(
                sourceCells.Select(cell => GetCellMatchKey(cell, sourcePart, options)).ToList(),
                targetCells.Select(cell => GetCellMatchKey(cell, targetPart, options)).ToList(),
                StringComparer.Ordinal);

            int sourceStart = 0;
            int targetStart = 0;

            foreach (MatchedIndexPair match in matchedCells) {
                AddTableCellRangeFindings(sourceCells, targetCells, sourceCellComparisonTexts, targetCellComparisonTexts, sourcePart, targetPart, tableIndex, tableDocumentOrder, sourceRowIndex, targetRowIndex, sourceStart, match.SourceIndex, targetStart, match.TargetIndex, result, options, comparisonWorkBudget);
                AnalyzeCellFormatting(sourceCells[match.SourceIndex], targetCells[match.TargetIndex], sourcePart, targetPart, tableIndex, tableDocumentOrder, targetRowIndex, match.SourceIndex, match.TargetIndex, result, options);
                sourceStart = match.SourceIndex + 1;
                targetStart = match.TargetIndex + 1;
            }

            AddTableCellRangeFindings(sourceCells, targetCells, sourceCellComparisonTexts, targetCellComparisonTexts, sourcePart, targetPart, tableIndex, tableDocumentOrder, sourceRowIndex, targetRowIndex, sourceStart, sourceCells.Count, targetStart, targetCells.Count, result, options, comparisonWorkBudget);
        }

        private static void AddTableCellRangeFindings(
            IReadOnlyList<OfficeXmlNode> sourceCells,
            IReadOnlyList<OfficeXmlNode> targetCells,
            IReadOnlyList<string> sourceCellComparisonTexts,
            IReadOnlyList<string> targetCellComparisonTexts,
            WordPartView? sourcePart,
            WordPartView? targetPart,
            int tableIndex,
            int tableDocumentOrder,
            int sourceRowIndex,
            int targetRowIndex,
            int sourceStart,
            int sourceEnd,
            int targetStart,
            int targetEnd,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            int sourceIndex = sourceStart;
            int targetIndex = targetStart;

            while (sourceIndex < sourceEnd && targetIndex < targetEnd) {
                if (targetEnd - targetIndex > sourceEnd - sourceIndex &&
                    targetIndex + 1 < targetEnd &&
                    GetCellSimilarity(sourceCellComparisonTexts[sourceIndex], targetCellComparisonTexts[targetIndex + 1], comparisonWorkBudget) >
                    Math.Max(MinimumTableAlignmentSimilarity, GetCellSimilarity(sourceCellComparisonTexts[sourceIndex], targetCellComparisonTexts[targetIndex], comparisonWorkBudget))) {
                    AddInsertedTableCellFinding(targetCells, tableIndex, tableDocumentOrder, targetRowIndex, targetIndex, result);
                    targetIndex++;
                    continue;
                }

                if (sourceEnd - sourceIndex > targetEnd - targetIndex &&
                    sourceIndex + 1 < sourceEnd &&
                    GetCellSimilarity(sourceCellComparisonTexts[sourceIndex + 1], targetCellComparisonTexts[targetIndex], comparisonWorkBudget) >
                    GetCellSimilarity(sourceCellComparisonTexts[sourceIndex], targetCellComparisonTexts[targetIndex], comparisonWorkBudget)) {
                    AddDeletedTableCellFinding(sourceCells, tableIndex, tableDocumentOrder, sourceRowIndex, targetRowIndex, sourceIndex, targetIndex, result);
                    sourceIndex++;
                    continue;
                }

                string sourceText = GetCellText(sourceCells[sourceIndex], out bool sourceMixed);
                string targetText = GetCellText(targetCells[targetIndex], out bool targetMixed);
                string sourceMatchText = GetCellMatchText(sourceCells[sourceIndex], sourcePart, options);
                string targetMatchText = GetCellMatchText(targetCells[targetIndex], targetPart, options);
                string sourceCellShape = GetCellShape(sourceCells[sourceIndex]);
                string targetCellShape = GetCellShape(targetCells[targetIndex]);

                if (!string.Equals(sourceMatchText, targetMatchText, StringComparison.Ordinal) ||
                    !string.Equals(sourceCellShape, targetCellShape, StringComparison.Ordinal)) {
                    result.Add(new WordComparisonFinding(
                        WordComparisonScope.TableCell,
                        WordComparisonChangeKind.Modified,
                        CellLocation(tableIndex, targetRowIndex, targetIndex),
                        sourceIndex,
                        targetIndex,
                        sourceText,
                        targetText,
                        AreComparisonTextEqual(sourceText, targetText, options) ? "Table cell structure changed." : "Table cell text changed.") { ModifiedCellSourceRow = sourceRowIndex, MixedCell = sourceMixed || targetMixed,
                        ChangesOnlyCellShape = string.Equals(sourceMatchText, targetMatchText, StringComparison.Ordinal) },
                        GetTableChildDocumentOrder(result, tableDocumentOrder, targetCells[targetIndex]));
                } else {
                    AnalyzeCellFormatting(sourceCells[sourceIndex], targetCells[targetIndex], sourcePart, targetPart, tableIndex, tableDocumentOrder, targetRowIndex, sourceIndex, targetIndex, result, options);
                }

                sourceIndex++;
                targetIndex++;
            }

            while (targetIndex < targetEnd) {
                AddInsertedTableCellFinding(targetCells, tableIndex, tableDocumentOrder, targetRowIndex, targetIndex, result);
                targetIndex++;
            }

            while (sourceIndex < sourceEnd) {
                AddDeletedTableCellFinding(sourceCells, tableIndex, tableDocumentOrder, sourceRowIndex, targetRowIndex, sourceIndex, targetIndex, result);
                sourceIndex++;
            }
        }

        private static void AddInsertedTableCellFinding(IReadOnlyList<OfficeXmlNode> targetCells, int tableIndex, int tableDocumentOrder, int targetRowIndex, int cellIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.TableCell,
                WordComparisonChangeKind.Inserted,
                CellLocation(tableIndex, targetRowIndex, cellIndex),
                null,
                cellIndex,
                null,
                GetCellText(targetCells[cellIndex]),
                "Table cell inserted."),
                GetTableChildDocumentOrder(result, tableDocumentOrder, targetCells[cellIndex]));
        }

        private static void AddDeletedTableCellFinding(IReadOnlyList<OfficeXmlNode> sourceCells, int tableIndex, int tableDocumentOrder, int sourceRowIndex, int targetRowIndex, int cellIndex, int targetIndex, WordComparisonResult result) {
            result.Add(new WordComparisonFinding(
                WordComparisonScope.TableCell,
                WordComparisonChangeKind.Deleted,
                CellLocation(tableIndex, sourceRowIndex, cellIndex),
                cellIndex,
                null,
                GetCellText(sourceCells[cellIndex]),
                null,
                "Table cell deleted.") { DeletedCellTargetRow = targetRowIndex, DeletedCellTargetIndex = targetIndex },
                GetTableChildDocumentOrder(result, tableDocumentOrder, sourceCells[cellIndex]));
        }

        // Myers' linear-space diff from OfficeIMO.Core keeps the alignment exact for large documents; the greedy
        // pass is only a fallback when the diff work limit is reached.
        private static IReadOnlyList<MatchedIndexPair> FindMatchingIndexes<T>(IReadOnlyList<T> source, IReadOnlyList<T> target, IEqualityComparer<T> comparer) where T : notnull {
            var keyComparer = new FingerprintedValueComparer<T>(comparer);
            OfficeDiffResult<FingerprintedValue<T>> diff = OfficeDiff.Compare(
                FingerprintedValue<T>.Create(source, comparer),
                FingerprintedValue<T>.Create(target, comparer),
                keyComparer);
            if (diff.LimitReached) {
                return FindGreedyMatchingIndexes(source, target, comparer);
            }

            var matches = new List<MatchedIndexPair>(diff.EqualCount);
            foreach (OfficeDiffEdit edit in diff.Edits) {
                if (edit.Operation != OfficeDiffOperation.Equal) continue;
                for (int offset = 0; offset < edit.OldLength; offset++) {
                    matches.Add(new MatchedIndexPair(edit.OldStart + offset, edit.NewStart + offset));
                }
            }

            return matches;
        }

        /// <summary>A value with its hash code and independent fingerprint computed once; both must agree before the comparer is asked.</summary>
        private readonly struct FingerprintedValue<T> where T : notnull {
            private FingerprintedValue(T value, int hashCode, ulong fingerprint) {
                Value = value;
                HashCode = hashCode;
                Fingerprint = fingerprint;
            }

            internal T Value { get; }
            internal int HashCode { get; }
            internal ulong Fingerprint { get; }

            internal static FingerprintedValue<T>[] Create(IReadOnlyList<T> values, IEqualityComparer<T> comparer) {
                var result = new FingerprintedValue<T>[values.Count];
                for (int index = 0; index < values.Count; index++) {
                    result[index] = new FingerprintedValue<T>(values[index], comparer.GetHashCode(values[index]), GetComparisonFingerprint(values[index]));
                }

                return result;
            }
        }

        private sealed class FingerprintedValueComparer<T> : IEqualityComparer<FingerprintedValue<T>> where T : notnull {
            private readonly IEqualityComparer<T> _comparer;

            internal FingerprintedValueComparer(IEqualityComparer<T> comparer) {
                _comparer = comparer;
            }

            public bool Equals(FingerprintedValue<T> x, FingerprintedValue<T> y) =>
                x.HashCode == y.HashCode && x.Fingerprint == y.Fingerprint && _comparer.Equals(x.Value, y.Value);

            public int GetHashCode(FingerprintedValue<T> obj) => obj.HashCode;
        }

        private static IReadOnlyList<MatchedIndexPair> FindGreedyMatchingIndexes<T>(IReadOnlyList<T> source, IReadOnlyList<T> target, IEqualityComparer<T> comparer) where T : notnull {
            var matches = new List<MatchedIndexPair>();
            var targetIndexes = new Dictionary<T, Queue<int>>(comparer);
            for (int targetIndex = 0; targetIndex < target.Count; targetIndex++) {
                if (!targetIndexes.TryGetValue(target[targetIndex], out Queue<int>? indexes)) {
                    indexes = new Queue<int>();
                    targetIndexes.Add(target[targetIndex], indexes);
                }

                indexes.Enqueue(targetIndex);
            }

            int targetCursor = 0;

            for (int sourceIndex = 0; sourceIndex < source.Count && targetCursor < target.Count; sourceIndex++) {
                if (!targetIndexes.TryGetValue(source[sourceIndex], out Queue<int>? indexes)) {
                    continue;
                }

                while (indexes.Count > 0 && indexes.Peek() < targetCursor) {
                    indexes.Dequeue();
                }

                if (indexes.Count > 0) {
                    int targetIndex = indexes.Dequeue();
                    matches.Add(new MatchedIndexPair(sourceIndex, targetIndex));
                    targetCursor = targetIndex + 1;
                }
            }

            return matches;
        }

        private static List<TableSnapshot> GetTableSnapshots(WordPackageView document, WordComparisonOptions options) {
            var snapshots = new List<TableSnapshot>();
            WordPartView? mainPart = document.Main;
            AddTableSnapshots(snapshots, mainPart, BodyOf(mainPart), BodyPartKey, BodyPartOrderBase, options);

            if (mainPart != null) {
                int headerIndex = 0;
                foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                    AddTableSnapshots(snapshots, headerPartKey.Key, HeaderRoot(headerPartKey.Key), headerPartKey.Value, HeaderPartOrderBase + (headerIndex * RelatedPartOrderStride), options);
                    headerIndex++;
                }

                int footerIndex = 0;
                foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                    AddTableSnapshots(snapshots, footerPartKey.Key, FooterRoot(footerPartKey.Key), footerPartKey.Value, FooterPartOrderBase + (footerIndex * RelatedPartOrderStride), options);
                    footerIndex++;
                }

                List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
                for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                    string noteId = GetNotePartKeyId(footnotes[footnoteIndex], footnoteIndex);
                    AddTableSnapshots(snapshots, FootnotesPart(mainPart), footnotes[footnoteIndex], FootnotePartKeyPrefix + noteId, FootnotePartOrderBase + (footnoteIndex * RelatedPartOrderStride), options);
                }

                List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
                for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                    string noteId = GetNotePartKeyId(endnotes[endnoteIndex], endnoteIndex);
                    AddTableSnapshots(snapshots, EndnotesPart(mainPart), endnotes[endnoteIndex], EndnotePartKeyPrefix + noteId, EndnotePartOrderBase + (endnoteIndex * RelatedPartOrderStride), options);
                }
            }

            return snapshots;
        }

        private static void AddTableSnapshots(List<TableSnapshot> snapshots, WordPartView? part, OfficeXmlNode container, string partKey, int orderBase, WordComparisonOptions options) {
            foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(container, orderBase)) {
                if (!ordered.Element.Is(W, "tbl")) {
                    continue;
                }

                OfficeXmlNode table = ordered.Element;
                string text = GetTableText(table);
                string matchText = GetTableMatchText(table, part, options);
                snapshots.Add(new TableSnapshot(table, part, text, NormalizeComparisonText(text, options), matchText, GetTableMatchKey(partKey, table, part, options), partKey, ordered.DocumentOrder));
            }
        }

        private const int MaximumTableContainerDepth = 128;

        /// <summary>The logical rows of a table, through its content-control and custom-XML row containers.</summary>
        private static List<OfficeXmlNode> TableRows(OfficeXmlNode table) {
            var rows = new List<OfficeXmlNode>();
            CollectTableContent(table, "tr", rows, 0);
            return rows;
        }

        /// <summary>The logical cells of a row, through its content-control and custom-XML cell containers.</summary>
        private static List<OfficeXmlNode> RowCells(OfficeXmlNode row) {
            var cells = new List<OfficeXmlNode>();
            CollectTableContent(row, "tc", cells, 0);
            return cells;
        }

        private static void CollectTableContent(OfficeXmlNode parent, string itemName, List<OfficeXmlNode> items, int depth) {
            for (OfficeXmlNode child = parent.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.Is(W, itemName)) {
                    // A cell is a boundary: its nested tables belong to that cell.
                    items.Add(child);
                    continue;
                }

                OfficeXmlNode content = child.Is(W, "sdt") ? child.Child(W, "sdtContent") : child.Is(W, "customXml") ? child : default;
                if (content.IsNone) {
                    continue;
                }

                if (depth >= MaximumTableContainerDepth) {
                    throw new InvalidDataException($"Table row or cell containers exceed the supported limit of {MaximumTableContainerDepth} levels.");
                }

                CollectTableContent(content, itemName, items, depth + 1);
            }
        }

        private static string GetTableText(OfficeXmlNode table) {
            return string.Join(TableRowSeparator, TableRows(table).Select(GetRowText).ToArray());
        }

        private static string GetRowText(OfficeXmlNode row) {
            return string.Join(" | ", RowCells(row).Select(GetCellText).ToArray());
        }

        private static string GetTableMatchText(OfficeXmlNode table, WordPartView? part, WordComparisonOptions options) {
            return string.Join(TableRowSeparator, TableRows(table).Select(row => GetRowMatchText(row, part, options)).ToArray());
        }

        private static string GetRowMatchText(OfficeXmlNode row, WordPartView? part, WordComparisonOptions options) {
            return string.Join(" | ", RowCells(row).Select(cell => GetCellMatchText(cell, part, options)).ToArray());
        }

        private static string GetTableMatchKey(string partKey, OfficeXmlNode table, WordPartView? part, WordComparisonOptions options) {
            List<OfficeXmlNode> rows = TableRows(table);
            return partKey + TableRowSeparator + string.Join(";", rows.Select(GetRowShape).ToArray()) + TableRowSeparator + string.Join(TableRowSeparator, rows.Select(row => GetRowMatchKey(row, part, options)).ToArray());
        }

        private static string GetRowMatchKey(OfficeXmlNode row, WordPartView? part, WordComparisonOptions options) {
            return GetRowShape(row) + TableRowSeparator + string.Join(TableRowSeparator, RowCells(row).Select(cell => EncodeMatchText(GetCellMatchText(cell, part, options))).ToArray());
        }

        private static string GetRowShape(OfficeXmlNode row) {
            List<OfficeXmlNode> cells = RowCells(row);
            return cells.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" +
                   string.Join(",", cells.Select(GetCellShape).ToArray());
        }

        private static string GetCellShape(OfficeXmlNode cell) {
            OfficeXmlNode properties = cell.Child(W, "tcPr");
            if (properties.IsNone) {
                return string.Empty;
            }

            string gridSpan = Int32Text(WVal(properties.Child(W, "gridSpan"))) ?? string.Empty;
            string horizontalMerge = GetMergeShapeValue(properties.Child(W, "hMerge"));
            string verticalMerge = GetMergeShapeValue(properties.Child(W, "vMerge"));
            return "span=" + gridSpan + ";h=" + horizontalMerge + ";v=" + verticalMerge;
        }

        /// <summary>The merge value of a cell's merge element: "continue" when the element has no value.</summary>
        private static string GetMergeShapeValue(OfficeXmlNode merge) {
            if (merge.IsNone) {
                return string.Empty;
            }

            return EnumToken(WVal(merge), "restart", "continue") ?? "continue";
        }

        private static IEnumerable<OfficeXmlNode> CellParagraphs(OfficeXmlNode cell) =>
            EnumerateComparableDescendants(cell).Where(node => IsCellParagraph(node, cell));

        private static bool IsCellParagraph(OfficeXmlNode node, OfficeXmlNode cell) =>
            node.Is(W, "p") && AncestorW(node, "tc") == cell;

        // Classify the cell during the same walk that reads its text.
        private static string GetCellText(OfficeXmlNode cell, out bool mixed) {
            mixed = false;
            var lines = new List<string>();
            foreach (var node in EnumerateComparableDescendants(cell)) {
                if (IsCellParagraph(node, cell)) lines.Add(GetParagraphText(node));
                if (node.NamespaceId == W && node.LocalName is "tbl" or "customXml" or "sdt" or "txbxContent" ||
                    node.Is(Mc, "AlternateContent") && node.Parent == cell) mixed = true;
            }
            return string.Join(CellParagraphSeparator, lines);
        }

        private static string GetCellText(OfficeXmlNode cell) {
            return string.Join(CellParagraphSeparator, CellParagraphs(cell).Select(GetParagraphText).ToArray());
        }

        private static string GetCellMatchText(OfficeXmlNode cell) {
            return GetCellMatchText(cell, null);
        }

        private static string GetCellMatchText(OfficeXmlNode cell, WordPartView? part) {
            return string.Join(CellParagraphSeparator, CellParagraphs(cell).Select(paragraph => GetParagraphMatchText(paragraph, part)).ToArray());
        }

        private static string GetCellMatchText(OfficeXmlNode cell, WordPartView? part, WordComparisonOptions options) {
            return string.Join(CellParagraphSeparator, CellParagraphs(cell).Select(paragraph => GetParagraphMatchText(paragraph, part, options)).ToArray());
        }

        private const string TableCellFormattingChangedMessage = "Table cell formatting changed.";

        private static void AnalyzeMatchedRowFormatting(
            OfficeXmlNode sourceRow,
            OfficeXmlNode targetRow,
            WordPartView? sourcePart,
            WordPartView? targetPart,
            int tableIndex,
            int tableDocumentOrder,
            int targetRowIndex,
            WordComparisonResult result,
            WordComparisonOptions options) {
            List<OfficeXmlNode> sourceCells = RowCells(sourceRow);
            List<OfficeXmlNode> targetCells = RowCells(targetRow);
            for (int cell = 0; cell < Math.Min(sourceCells.Count, targetCells.Count); cell++) {
                AnalyzeCellFormatting(sourceCells[cell], targetCells[cell], sourcePart, targetPart, tableIndex, tableDocumentOrder, targetRowIndex, cell, cell, result, options);
            }
        }

        /// <summary>Reports a cell whose text is the same but whose effective formatting, table style regions included, isn't.</summary>
        private static void AnalyzeCellFormatting(
            OfficeXmlNode sourceCell,
            OfficeXmlNode targetCell,
            WordPartView? sourcePart,
            WordPartView? targetPart,
            int tableIndex,
            int tableDocumentOrder,
            int targetRowIndex,
            int sourceCellIndex,
            int targetCellIndex,
            WordComparisonResult result,
            WordComparisonOptions options) {
            if (!options.CompareRunFormatting && !options.CompareEffectiveFormatting) return;
            if (string.Equals(GetCellFormatSignature(sourceCell, sourcePart, options), GetCellFormatSignature(targetCell, targetPart, options), StringComparison.Ordinal)) return;

            result.Add(new WordComparisonFinding(
                WordComparisonScope.TableCell,
                WordComparisonChangeKind.Modified,
                CellLocation(tableIndex, targetRowIndex, targetCellIndex),
                sourceCellIndex,
                targetCellIndex,
                GetCellText(sourceCell),
                GetCellText(targetCell),
                TableCellFormattingChangedMessage),
                GetTableChildDocumentOrder(result, tableDocumentOrder, targetCell));
        }

        // Each table's descendant order, indexed once per comparison: a style change can report every cell of a table.
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<WordComparisonResult, Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, int>>> TableDescendantOrders = new();

        private static int GetTableChildDocumentOrder(WordComparisonResult result, int tableDocumentOrder, OfficeXmlNode child) {
            OfficeXmlNode table = AncestorW(child, "tbl");
            if (table.IsNone) return tableDocumentOrder;
            Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, int>> tables = TableDescendantOrders.GetOrCreateValue(result);
            if (!tables.TryGetValue(table, out Dictionary<OfficeXmlNode, int>? order)) {
                order = new Dictionary<OfficeXmlNode, int>();
                int offset = 1;
                foreach (OfficeXmlNode descendant in Descendants(table)) order[descendant] = offset++;
                tables.Add(table, order);
            }
            return order.TryGetValue(child, out int position) ? tableDocumentOrder + position : tableDocumentOrder;
        }

        /// <summary>
        /// The effective formatting of a cell, its paragraphs and text, with the table style's regions applied. Runs that
        /// format alike are merged, so the same text split into different runs compares equal. The text only places the
        /// formatting, so it's normalized the way the cells were matched: with <see cref="WordComparisonOptions.IgnoreWhitespace"/>
        /// whitespace is left out (it can move across run boundaries), and with <see cref="WordComparisonOptions.IgnoreCase"/> case is.
        /// </summary>
        private static string GetCellFormatSignature(OfficeXmlNode cell, WordPartView? part, WordComparisonOptions options) {
            var builder = new StringBuilder(GetEffectiveCellFormatSignature(cell, part, options));
            foreach (OfficeXmlNode paragraph in CellParagraphs(cell)) {
                builder.Append('\u001e').Append(GetParagraphFormatSignature(paragraph, part, options));
                string? previous = null;
                foreach (OfficeXmlNode run in EnumerateComparableDescendants(paragraph)) {
                    if (!run.Is(W, "r") || AncestorW(run, "p") != paragraph) continue;
                    // Note reference marks and pictures are formatted too, so they count as content.
                    string text = GetRunText(run, markObjects: true);
                    if (options.IgnoreWhitespace) text = string.Concat(text.Where(character => !char.IsWhiteSpace(character)));
                    if (text.Length == 0) continue;
                    if (options.IgnoreCase) text = text.ToUpperInvariant();
                    string signature = options.CompareRunFormatting ? GetRunFormatSignature(run, part, paragraph, options) : string.Empty;
                    if (!string.Equals(signature, previous, StringComparison.Ordinal)) {
                        builder.Append('\u001f').Append(signature).Append('\u001d');
                        previous = signature;
                    }
                    builder.Append(text);
                }
            }
            return builder.ToString();
        }

        private static string GetCellMatchKey(OfficeXmlNode cell, WordPartView? part) {
            return GetCellShape(cell) + CellParagraphSeparator + GetCellMatchText(cell, part);
        }

        private static string GetCellMatchKey(OfficeXmlNode cell, WordPartView? part, WordComparisonOptions options) {
            return GetCellShape(cell) + CellParagraphSeparator + GetCellMatchText(cell, part, options);
        }

        private static string EncodeMatchText(string value) {
            return value.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" + value;
        }

        private static double GetRowSimilarity(
            OfficeXmlNode source,
            string sourceComparisonText,
            OfficeXmlNode target,
            string targetComparisonText,
            ComparisonWorkBudget comparisonWorkBudget) {
            var left = RowCells(source);
            var right = RowCells(target);
            if (left.Count != right.Count) {
                // Inserting a column must not hide a matching row when a row was also
                // inserted. Require the populated cells of the narrower row in order.
                if (left.Count > right.Count) (left, right) = (right, left);
                int matched = 0, index = 0;
                foreach (var cell in left) {
                    var text = GetCellText(cell);
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    while (index < right.Count && GetCellText(right[index]) != text) index++;
                    if (index == right.Count) return 0;
                    index++;
                    matched++;
                }
                return matched >= 2 ? 1 : 0;
            }

            return GetContainmentAwareTextSimilarity(sourceComparisonText, targetComparisonText, comparisonWorkBudget);
        }

        private static double GetRowAlignmentPrefilterSimilarity(
            OfficeXmlNode source,
            string sourceComparisonText,
            OfficeXmlNode target,
            string targetComparisonText,
            ComparisonWorkBudget comparisonWorkBudget) {
            if (RowCells(source).Count != RowCells(target).Count) {
                return 0;
            }

            return GetBoundedTextSimilarity(sourceComparisonText, targetComparisonText, comparisonWorkBudget);
        }

        private static double GetTableSimilarity(TableSnapshot source, TableSnapshot target, ComparisonWorkBudget comparisonWorkBudget) {
            if (!string.Equals(source.PartKey, target.PartKey, StringComparison.Ordinal)) {
                return 0;
            }

            return GetTextSimilarity(source.ComparisonText, target.ComparisonText, comparisonWorkBudget);
        }

        private static double GetCellSimilarity(string sourceComparisonText, string targetComparisonText, ComparisonWorkBudget comparisonWorkBudget) {
            return GetTextSimilarity(sourceComparisonText, targetComparisonText, comparisonWorkBudget);
        }

        /// <summary>
        /// A path of element names and ordinals among same-named siblings; siblings share a parent, so their names tell
        /// the same element kinds apart.
        /// </summary>
        private static string GetStableElementPath(OfficeXmlNode element, SiblingOrdinals? ordinals = null) => GetStableElementPathRelativeTo(element, default, ordinals);

        private static string GetStableElementPathRelativeTo(OfficeXmlNode element, OfficeXmlNode root, SiblingOrdinals? ordinals = null) {
            var segments = new Stack<string>();
            OfficeXmlNode current = element;
            while (!current.IsNone && !current.Parent.IsNone && current != root) {
                OfficeXmlNode parent = current.Parent;
                int ordinal = ordinals?.Of(current, parent) ?? CountSameNamed(parent.FirstChild, current);
                segments.Push("{" + current.NamespaceUri + "}" + current.LocalName + "[" + ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]");
                current = parent;
            }

            return string.Join("/", segments.ToArray());
        }

        /// <summary>The siblings named like <paramref name="element"/> from <paramref name="first"/> up to it, or -1 when it is before <paramref name="first"/>.</summary>
        private static int CountSameNamed(OfficeXmlNode first, OfficeXmlNode element) {
            string namespaceUri = element.NamespaceUri, localName = element.LocalName;
            int count = 0;
            for (OfficeXmlNode sibling = first; sibling != element; sibling = sibling.NextSibling) {
                if (sibling.IsNone) return -1;
                if (string.Equals(sibling.LocalName, localName, StringComparison.Ordinal) &&
                    string.Equals(sibling.NamespaceUri, namespaceUri, StringComparison.Ordinal)) {
                    count++;
                }
            }
            return count;
        }

        /// <summary>
        /// Ordinals among same-named siblings. Each parent remembers the last element counted, so the rows of a long table are
        /// counted once instead of again for every row. Notes follow their references, so one can be asked about after a
        /// later one; its siblings are then all counted at once.
        /// </summary>
        private sealed class SiblingOrdinals {
            private readonly Dictionary<(OfficeXmlNode Parent, string LocalName, string NamespaceUri), (OfficeXmlNode Element, int Ordinal)> _last = new();
            private readonly Dictionary<(OfficeXmlNode Parent, string LocalName, string NamespaceUri), Dictionary<OfficeXmlNode, int>> _all = new();

            internal int Of(OfficeXmlNode element, OfficeXmlNode parent) {
                var key = (parent, element.LocalName, element.NamespaceUri);
                if (_all.TryGetValue(key, out Dictionary<OfficeXmlNode, int>? all)) return all[element];
                (OfficeXmlNode from, int ordinal) = _last.TryGetValue(key, out var last) ? last : (parent.FirstChild, 0);
                int count = CountSameNamed(from, element);
                if (count < 0) {
                    _all[key] = all = new Dictionary<OfficeXmlNode, int>();
                    foreach (OfficeXmlNode sibling in parent.Children()) {
                        if (sibling.LocalName == key.LocalName && sibling.NamespaceUri == key.NamespaceUri) all[sibling] = all.Count;
                    }
                    return all[element];
                }
                _last[key] = (element, ordinal + count);
                return ordinal + count;
            }
        }

        private static string TableLocation(int tableIndex) {
            return "table[" + tableIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";
        }

        private static string RowLocation(int tableIndex, int rowIndex) {
            return TableLocation(tableIndex) + "/row[" + rowIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";
        }

        private static string CellLocation(int tableIndex, int rowIndex, int cellIndex) {
            return RowLocation(tableIndex, rowIndex) + "/cell[" + cellIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";
        }

        private readonly struct OrderedElement {
            internal OrderedElement(OfficeXmlNode element, int documentOrder) {
                Element = element;
                DocumentOrder = documentOrder;
            }

            internal OfficeXmlNode Element { get; }

            internal int DocumentOrder { get; }
        }

        private readonly struct MatchedIndexPair {
            internal MatchedIndexPair(int sourceIndex, int targetIndex) {
                SourceIndex = sourceIndex;
                TargetIndex = targetIndex;
            }

            internal int SourceIndex { get; }

            internal int TargetIndex { get; }
        }

        private sealed class TableSnapshot {
            internal TableSnapshot(OfficeXmlNode table, WordPartView? part, string text, string comparisonText, string matchText, string matchKey, string partKey, int documentOrder) {
                Table = table;
                Part = part;
                Text = text;
                ComparisonText = comparisonText;
                MatchText = matchText;
                MatchKey = matchKey;
                PartKey = partKey;
                DocumentOrder = documentOrder;
            }

            internal OfficeXmlNode Table { get; }

            internal WordPartView? Part { get; }

            internal string Text { get; }

            internal string ComparisonText { get; }

            internal string MatchText { get; }

            internal string MatchKey { get; }

            internal string PartKey { get; }

            internal int DocumentOrder { get; }
        }

    }
}
