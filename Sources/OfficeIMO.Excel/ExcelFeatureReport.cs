using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Workbook-level feature and compatibility report.
    /// </summary>
    public sealed partial class ExcelFeatureReport {
        private readonly List<ExcelFeatureFinding> _features = new List<ExcelFeatureFinding>();

        internal ExcelFeatureReport(IReadOnlyList<ExcelFeatureFinding> features) {
            ArgumentNullException.ThrowIfNull(features);
            _features.AddRange(features);
        }

        /// <summary>
        /// Features discovered in the workbook.
        /// </summary>
        public IReadOnlyList<ExcelFeatureFinding> Features => _features;

        /// <summary>
        /// Features OfficeIMO can author or edit directly.
        /// </summary>
        public IReadOnlyList<ExcelFeatureFinding> EditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Editable)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO can partly author or edit.
        /// </summary>
        public IReadOnlyList<ExcelFeatureFinding> PartiallyEditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.PartiallyEditable)
            .ToArray();

        /// <summary>
        /// Advanced features OfficeIMO should preserve but cannot fully author or edit yet.
        /// </summary>
        public IReadOnlyList<ExcelFeatureFinding> PreservedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Preserved)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO does not meaningfully support yet.
        /// </summary>
        public IReadOnlyList<ExcelFeatureFinding> UnsupportedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Unsupported)
            .ToArray();

        /// <summary>
        /// Whether the workbook contains advanced features that should be checked before edit-heavy round trips.
        /// </summary>
        public bool HasAdvancedFeatures => PreservedFeatures.Count > 0 || UnsupportedFeatures.Count > 0;

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureName">First filter to match.</param>
        /// <param name="additionalNames">Additional filters to match.</param>
        public IReadOnlyList<ExcelFeatureFinding> FindFeatures(string featureName, params string[] additionalNames) {
            ArgumentNullException.ThrowIfNull(additionalNames);
            return FindFeatures(new[] { featureName }.Concat(additionalNames));
        }

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureNames">Feature names to match, for example <c>VBA macros</c> or <c>External workbook links</c>.</param>
        public IReadOnlyList<ExcelFeatureFinding> FindFeatures(IEnumerable<string> featureNames) {
            ArgumentNullException.ThrowIfNull(featureNames);
            var names = new HashSet<string>(featureNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (names.Count == 0) return Array.Empty<ExcelFeatureFinding>();

            return _features
                .Where(feature => names.Contains(feature.Name))
                .ToArray();
        }

        /// <summary>
        /// Returns discovered features with one of the provided support levels.
        /// </summary>
        /// <param name="supportLevel">First filter to match.</param>
        /// <param name="additionalLevels">Additional filters to match.</param>
        public IReadOnlyList<ExcelFeatureFinding> FindFeatures(OfficeFeatureSupportLevel supportLevel, params OfficeFeatureSupportLevel[] additionalLevels) {
            ArgumentNullException.ThrowIfNull(additionalLevels);
            return FindFeatures(new[] { supportLevel }.Concat(additionalLevels));
        }

        /// <summary>
        /// Returns discovered features with one of the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to match.</param>
        public IReadOnlyList<ExcelFeatureFinding> FindFeatures(IEnumerable<OfficeFeatureSupportLevel> supportLevels) {
            ArgumentNullException.ThrowIfNull(supportLevels);

            var levels = new HashSet<OfficeFeatureSupportLevel>(supportLevels);
            return _features
                .Where(feature => levels.Contains(feature.SupportLevel))
                .ToArray();
        }

        /// <summary>
        /// Throws when the workbook contains unsupported features.
        /// </summary>
        public ExcelFeatureReport EnsureNoUnsupportedFeatures() {
            if (UnsupportedFeatures.Count > 0) {
                ThrowBlockedFeatures("Unsupported workbook features", UnsupportedFeatures);
            }

            return this;
        }

        /// <summary>
        /// Throws when the workbook contains preserve-only or unsupported advanced features.
        /// </summary>
        public ExcelFeatureReport EnsureNoAdvancedFeatures() {
            if (HasAdvancedFeatures) {
                ThrowBlockedFeatures("Advanced workbook features need review before edit-heavy round trips", PreservedFeatures.Concat(UnsupportedFeatures));
            }

            return this;
        }

        /// <summary>
        /// Throws when the workbook contains any of the named features.
        /// </summary>
        /// <param name="featureName">First filter to match.</param>
        /// <param name="additionalNames">Additional filters to match.</param>
        public ExcelFeatureReport EnsureNoFeatures(string featureName, params string[] additionalNames) {
            ArgumentNullException.ThrowIfNull(additionalNames);
            return EnsureNoFeatures(new[] { featureName }.Concat(additionalNames));
        }

        /// <summary>
        /// Throws when the workbook contains any of the named features.
        /// </summary>
        /// <param name="featureNames">Feature names to reject, for example <c>VBA macros</c> or <c>External workbook links</c>.</param>
        public ExcelFeatureReport EnsureNoFeatures(IEnumerable<string> featureNames) {
            var matches = FindFeatures(featureNames);
            if (matches.Count > 0) {
                ThrowBlockedFeatures("Workbook contains blocked features", matches);
            }

            return this;
        }

        /// <summary>
        /// Throws when the workbook contains any features with the provided support levels.
        /// </summary>
        /// <param name="supportLevel">First filter to match.</param>
        /// <param name="additionalLevels">Additional filters to match.</param>
        public ExcelFeatureReport EnsureNoFeatures(OfficeFeatureSupportLevel supportLevel, params OfficeFeatureSupportLevel[] additionalLevels) {
            ArgumentNullException.ThrowIfNull(additionalLevels);
            return EnsureNoFeatures(new[] { supportLevel }.Concat(additionalLevels));
        }

        /// <summary>
        /// Throws when the workbook contains any features with the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to reject.</param>
        public ExcelFeatureReport EnsureNoFeatures(IEnumerable<OfficeFeatureSupportLevel> supportLevels) {
            var matches = FindFeatures(supportLevels);
            if (matches.Count > 0) {
                ThrowBlockedFeatures("Workbook contains blocked feature support levels", matches);
            }

            return this;
        }

        /// <summary>
        /// Returns a compact Markdown report of discovered workbook features and support status.
        /// </summary>
        public string ToMarkdown() {
            var builder = new StringBuilder();
            builder.AppendLine("# Excel Feature Report");
            builder.AppendLine();
            builder.AppendLine($"Total findings: {Features.Count}");
            builder.AppendLine($"Editable features: {EditableFeatures.Count}");
            builder.AppendLine($"Partially editable features: {PartiallyEditableFeatures.Count}");
            builder.AppendLine($"Preserved features: {PreservedFeatures.Count}");
            builder.AppendLine($"Unsupported features: {UnsupportedFeatures.Count}");
            builder.AppendLine();
            builder.AppendLine("## Capability Preflight");
            builder.AppendLine();
            builder.AppendLine("| Capability | Can attempt | Diagnostics |");
            builder.AppendLine("| --- | --- | --- |");
            foreach (ExcelPreflightCapability capability in global::OfficeIMO.Internal.EnumCompat.GetValues<ExcelPreflightCapability>()) {
                builder.Append("| ");
                builder.Append(capability);
                builder.Append(" | ");
                builder.Append(Can(capability) ? "yes" : "no");
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", GetCapabilityDiagnostics(capability))));
                builder.AppendLine(" |");
            }

            builder.AppendLine();
            builder.AppendLine("## Repair Hints");
            builder.AppendLine();
            builder.AppendLine("| Capability | Feature | Action | Command | Details |");
            builder.AppendLine("| --- | --- | --- | --- | --- |");
            foreach (ExcelPreflightCapability capability in global::OfficeIMO.Internal.EnumCompat.GetValues<ExcelPreflightCapability>()) {
                foreach (ExcelPreflightRepairHint hint in GetRepairHints(capability)) {
                    builder.Append("| ");
                    builder.Append(EscapeMarkdownCell(capability.ToString()));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.FeatureName));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Action));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Command ?? string.Empty));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Details ?? string.Empty));
                    builder.AppendLine(" |");
                }
            }

            builder.AppendLine();
            builder.AppendLine("| Category | Feature | Count | Support | Scope | Note | Details |");
            builder.AppendLine("| --- | --- | --- | --- | --- | --- | --- |");

            foreach (ExcelFeatureFinding feature in Features) {
                builder.Append("| ");
                builder.Append(EscapeMarkdownCell(feature.Category));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Name));
                builder.Append(" | ");
                builder.Append(feature.Count);
                builder.Append(" | ");
                builder.Append(feature.SupportLevel);
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Scope ?? string.Empty));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Note));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(FormatDetails(feature.Details)));
                builder.AppendLine(" |");
            }

            return builder.ToString();
        }

        private static string FormatDetails(IReadOnlyList<string> details) {
            if (details.Count == 0) return string.Empty;
            const int maxDetails = 8;
            if (details.Count <= maxDetails) {
                return string.Join("; ", details);
            }

            return string.Join("; ", details.Take(maxDetails)) + $"; +{details.Count - maxDetails} more";
        }

        private static string EscapeMarkdownCell(string value) {
            return value.Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }

        private static void ThrowBlockedFeatures(string message, IEnumerable<ExcelFeatureFinding> findings) {
            var formatted = findings
                .OrderBy(feature => feature.Name, StringComparer.OrdinalIgnoreCase)
                .Select(FormatBlockedFeature)
                .ToArray();
            throw new InvalidOperationException(message + ": " + string.Join(", ", formatted));
        }

        private static string FormatBlockedFeature(ExcelFeatureFinding feature) {
            string summary = $"{feature.Name} ({feature.Count}, {feature.SupportLevel})";
            if (feature.Details.Count == 0) {
                return summary;
            }

            const int maxDetails = 3;
            string details = string.Join("; ", feature.Details.Take(maxDetails));
            if (feature.Details.Count > maxDetails) {
                details += $"; +{feature.Details.Count - maxDetails} more";
            }

            return summary + " [" + details + "]";
        }
    }

    /// <summary>
    /// One feature discovered in a workbook.
    /// </summary>
    public sealed class ExcelFeatureFinding {
        internal ExcelFeatureFinding(string category, string name, OfficeFeatureSupportLevel supportLevel, int count, string? scope, string note,
            IReadOnlyList<string>? details = null) {
            Category = string.IsNullOrWhiteSpace(category) ? throw new ArgumentNullException(nameof(category)) : category;
            Name = string.IsNullOrWhiteSpace(name) ? throw new ArgumentNullException(nameof(name)) : name;
            SupportLevel = supportLevel;
            Count = count;
            Scope = string.IsNullOrWhiteSpace(scope) ? null : scope;
            Note = string.IsNullOrWhiteSpace(note) ? string.Empty : note;
            Details = details ?? Array.Empty<string>();
        }

        /// <summary>
        /// Broad feature area, for example calculation, visualization, or compatibility.
        /// </summary>
        public string Category { get; }

        /// <summary>
        /// Feature name.
        /// </summary>
        public string Name { get; }

        /// <summary>
        /// OfficeIMO support status for this feature.
        /// </summary>
        public OfficeFeatureSupportLevel SupportLevel { get; }

        /// <summary>
        /// Number of matching items discovered.
        /// </summary>
        public int Count { get; }

        /// <summary>
        /// Optional workbook or worksheet scope.
        /// </summary>
        public string? Scope { get; }

        /// <summary>
        /// Short explanation of what OfficeIMO can do with this feature today.
        /// </summary>
        public string Note { get; }

        /// <summary>
        /// Optional package, relationship, or worksheet details that explain where the feature was found.
        /// </summary>
        public IReadOnlyList<string> Details { get; }
    }

    public partial class ExcelDocument {
        /// <summary>
        /// Inspects workbook features and reports which ones OfficeIMO can edit, partially edit, preserve, or does not support yet.
        /// </summary>
        public ExcelFeatureReport InspectFeatures() {
            var features = new List<ExcelFeatureFinding>();
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            if (workbookPart.IsNone) throw new InvalidOperationException("WorkbookPart is missing.");
            OfficeXmlNode workbookMarkup = workbookPart.Root;
            if (workbookMarkup.IsNone) throw new InvalidOperationException("Workbook is missing.");
            List<OfficeXmlNode> sheetElements = workbookMarkup.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet").ToList();

            Add(features, "Workbook", "Worksheets", OfficeFeatureSupportLevel.Editable, sheetElements.Count, null,
                "Worksheets can be created, renamed, moved, hidden, inspected, copied, and removed.");

            int nonWorksheetSheetCount = 0;
            var nonWorksheetSheetDetails = new List<string>();
            int namedRangeCount = workbookMarkup.Child(spreadsheet, "definedNames").Children(spreadsheet, "definedName").ToList().Count;
            Add(features, "Workbook", "Named ranges", OfficeFeatureSupportLevel.Editable, namedRangeCount, null,
                "Workbook and sheet-local named ranges are editable.");

            int tableCount = 0;
            int chartCount = 0;
            int pivotCount = 0;
            int dataValidationCount = 0;
            int conditionalFormattingCount = 0;
            int sparklineCount = 0;
            int pdfUnrenderedPivotCount = 0;
            int pdfUnrenderedSparklineCount = 0;
            int legacyCommentCount = 0;
            int threadedCommentPartCount = 0;
            int imagePartCount = 0;
            int oleObjectCount = 0;
            int formControlCount = 0;
            int externalHyperlinkCount = 0;
            int pdfUnsupportedChartCount = 0;
            int pdfUnreadableChartCount = 0;
            int pdfUnsupportedImageCount = 0;
            int pdfUnsupportedHyperlinkCount = 0;
            int pdfUnrenderedDrawingShapeCount = 0;
            int pdfUnsupportedPrintAreaCount = 0;
            int pdfUnsupportedHeaderFooterFormattingCount = 0;
            var threadedCommentDetails = new List<string>();
            var oleObjectDetails = new List<string>();
            var formControlDetails = new List<string>();
            var externalHyperlinkDetails = new List<string>();
            var pdfUnsupportedChartDetails = new List<string>();
            var pdfUnreadableChartDetails = new List<string>();
            var pdfUnsupportedImageDetails = new List<string>();
            var pdfUnsupportedHyperlinkDetails = new List<string>();
            var pdfUnsupportedPrintAreaDetails = new List<string>();
            var pdfUnsupportedHeaderFooterFormattingDetails = new List<string>();
            var pivotDetails = new List<string>();
            var pdfUnrenderedPivotDetails = new List<string>();
            var sparklineDetails = new List<string>();
            var pdfUnrenderedSparklineDetails = new List<string>();
            var pdfUnrenderedDrawingShapeDetails = new List<string>();
            var threadedCommentPeople = ExcelSheet.ReadThreadedPeople(workbookPart);
            var defaultPdfExportSheetsByName = new Dictionary<string, ExcelSheet>(StringComparer.OrdinalIgnoreCase);

            foreach (OfficeXmlNode sheet in sheetElements) {
                string? relationshipId = ReadSheetRelationshipId(sheet);
                if (string.IsNullOrWhiteSpace(relationshipId)) {
                    continue;
                }

                string sheetName = sheet.Attribute("name") ?? string.Empty;
                ExcelPartRef worksheetPart = workbookPart.GetRequiredPartById(relationshipId!);
                if (worksheetPart.Kind != ExcelPartKind.Worksheet) {
                    nonWorksheetSheetCount++;
                    nonWorksheetSheetDetails.Add($"{sheetName}: {worksheetPart.PartTypeName} ({worksheetPart.Uri})");
                    continue;
                }

                var excelSheet = new ExcelSheet(this, workbookPart, sheet);
                OfficeXmlNode worksheetMarkup = worksheetPart.Root;
                bool isVisibleForDefaultPdfExport = !IsHiddenSheet(sheet);
                if (isVisibleForDefaultPdfExport && !string.IsNullOrWhiteSpace(sheetName)) {
                    defaultPdfExportSheetsByName[sheetName] = excelSheet;
                }
                tableCount += worksheetPart.PartsOfKind(ExcelPartKind.Table).Count();
                int sheetPivotCount = worksheetPart.PartsOfKind(ExcelPartKind.Pivot).Count();
                pivotCount += sheetPivotCount;
                if (worksheetMarkup.Exists) {
                    dataValidationCount += ExcelSheet.EnumerateDataValidationRules(worksheetMarkup).Count();
                    conditionalFormattingCount += worksheetMarkup.Descendants(spreadsheet, "cfRule").Count;
                    conditionalFormattingCount += ExcelWorksheetMarkupScan.SelfAndDescendants(worksheetMarkup).Skip(1)
                        .Count(element => element.Is("http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", "cfRule"));
                }
                IReadOnlyList<ExcelWorksheetSparklineInfo> sheetSparklines = ExcelWorksheetSparklineResolver.FindSparklines(worksheetMarkup);
                int sheetSparklineCount = sheetSparklines.Count;
                sparklineCount += sheetSparklineCount;
                if (sheetPivotCount > 0) pivotDetails.Add($"{sheetName}: {sheetPivotCount} pivot table(s)");
                if (sheetSparklineCount > 0) {
                    sparklineDetails.AddRange(sheetSparklines.Select(sparkline => $"{sheetName}!{sparkline.CellReference}: sparkline"));
                }
                if (isVisibleForDefaultPdfExport) {
                    int sheetUnrenderedPivotCount = sheetPivotCount > 0 ? CountPdfUnrenderablePivotTables(excelSheet, worksheetPart) : 0;
                    pdfUnrenderedPivotCount += sheetUnrenderedPivotCount;
                    pdfUnrenderedSparklineCount += sheetSparklineCount;
                    if (sheetUnrenderedPivotCount > 0) pdfUnrenderedPivotDetails.Add($"{sheetName}: {sheetUnrenderedPivotCount} pivot table(s)");
                    if (sheetSparklineCount > 0) {
                        pdfUnrenderedSparklineDetails.AddRange(sheetSparklines.Select(sparkline => $"{sheetName}!{sparkline.CellReference}: sparkline"));
                    }
                }
                legacyCommentCount += worksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root
                    .Child(spreadsheet, "commentList").Children(spreadsheet, "comment").ToList().Count;
                var threadedComments = ExcelSheet.ReadThreadedComments(worksheetPart, threadedCommentPeople, sheetName);
                threadedCommentPartCount += threadedComments.Count;
                foreach (var threadedComment in threadedComments) {
                    string author = string.IsNullOrWhiteSpace(threadedComment.Author) ? threadedComment.PersonId ?? "unknown author" : threadedComment.Author!;
                    threadedCommentDetails.Add($"{sheetName}: {threadedComment.CellReference} by {author}");
                }

                var images = excelSheet.Images.ToList();
                imagePartCount += images.Count;
                foreach (ExcelImage image in images) {
                    if (isVisibleForDefaultPdfExport && !IsPdfSupportedWorksheetImage(image, out string reason)) {
                        pdfUnsupportedImageCount++;
                        pdfUnsupportedImageDetails.Add($"{sheetName}!{ExcelA1.CellReference(image.RowIndex, image.ColumnIndex)}: {reason}");
                    }
                }
                IReadOnlyList<string> inCellImageReferences = excelSheet.GetInCellImageCellReferences();
                imagePartCount += inCellImageReferences.Count;
                if (isVisibleForDefaultPdfExport) {
                    pdfUnsupportedImageCount += inCellImageReferences.Count;
                    pdfUnsupportedImageDetails.AddRange(inCellImageReferences.Select(reference =>
                        $"{sheetName}!{reference}: native in-cell images are not rendered by the first-party PDF writer."));
                }

                var charts = excelSheet.DrawnCharts.ToList();
                chartCount += charts.Count;
                foreach (ExcelChart chart in charts.Where(_ => isVisibleForDefaultPdfExport)) {
                    if (!chart.TryGetSnapshot(out ExcelChartInfo snapshot)) {
                        pdfUnreadableChartCount++;
                        pdfUnreadableChartDetails.Add($"{sheetName}: {GetSafeChartDisplayName(chart)} data could not be read into a PDF snapshot.");
                        continue;
                    }

                    if (!HasRenderablePdfChartData(snapshot)) {
                        pdfUnreadableChartCount++;
                        pdfUnreadableChartDetails.Add($"{sheetName}: {GetChartDisplayName(snapshot)} does not contain renderable chart categories and series.");
                    } else if (!IsPdfSupportedChartType(snapshot.ChartType)) {
                        pdfUnsupportedChartCount++;
                        pdfUnsupportedChartDetails.Add($"{sheetName}: {snapshot.ChartType} ({GetChartDisplayName(snapshot)})");
                    } else {
                        List<string> unsupportedComboDetails = GetPdfUnsupportedComboChartDetails(snapshot, sheetName);
                        if (unsupportedComboDetails.Count > 0) {
                            pdfUnsupportedChartCount++;
                            pdfUnsupportedChartDetails.AddRange(unsupportedComboDetails);
                        }
                    }
                }
                List<ExcelChart> modernCharts = excelSheet.ChartExCharts.Where(chart => !chart.IsDrawn).ToList();
                chartCount += modernCharts.Count;
                if (isVisibleForDefaultPdfExport) {
                    pdfUnsupportedChartCount += modernCharts.Count;
                    pdfUnsupportedChartDetails.AddRange(modernCharts.Select(chart =>
                        $"{sheetName}: {chart.ChartExType?.ToString() ?? "Excel 2016"} ChartEx ({chart.Name})"));
                }
                if (isVisibleForDefaultPdfExport) {
                    ExcelSheet.ExcelHeaderFooterInfo headerFooter = excelSheet.GetHeaderFooter();
                    AddUnsupportedHeaderFooterImages(headerFooter, sheetName, ref pdfUnsupportedImageCount, pdfUnsupportedImageDetails);
                    AddUnsupportedHeaderFooterFormatting(headerFooter, sheetName, ref pdfUnsupportedHeaderFooterFormattingCount, pdfUnsupportedHeaderFooterFormattingDetails);
                    AddUnsupportedPrintArea(excelSheet, sheetName, ref pdfUnsupportedPrintAreaCount, pdfUnsupportedPrintAreaDetails);
                    AddUnrenderedDrawingShapes(excelSheet, sheetName, ref pdfUnrenderedDrawingShapeCount, pdfUnrenderedDrawingShapeDetails);
                    AddUnsupportedWorksheetHyperlinks(workbookPart, sheetElements, worksheetMarkup, sheetName, ref pdfUnsupportedHyperlinkCount, pdfUnsupportedHyperlinkDetails);
                    AddUnsupportedDrawingHyperlinks(worksheetPart, sheetName, ref pdfUnsupportedHyperlinkCount, pdfUnsupportedHyperlinkDetails);
                }
                int sheetOleObjects = ExcelSheet.CountOleObjects(worksheetMarkup);
                int sheetFormControls = ExcelSheet.CountFormControls(worksheetMarkup);
                oleObjectCount += sheetOleObjects;
                formControlCount += sheetFormControls;
                var worksheetHyperlinks = worksheetPart.Hyperlinks().ToList();
                externalHyperlinkCount += worksheetHyperlinks.Count;
                if (sheetOleObjects > 0) oleObjectDetails.Add($"{sheetName}: {sheetOleObjects} OLE object(s)");
                if (sheetFormControls > 0) formControlDetails.Add($"{sheetName}: {sheetFormControls} form control marker(s)");
                foreach ((string id, Uri target, _) in worksheetHyperlinks) {
                    externalHyperlinkDetails.Add($"{sheetName}: {id} -> {target}");
                    if (isVisibleForDefaultPdfExport && !IsSupportedPdfExternalHyperlink(target)) {
                        pdfUnsupportedHyperlinkCount++;
                        pdfUnsupportedHyperlinkDetails.Add($"{sheetName}: {id} -> {target} is not an absolute URI supported by the first-party PDF hyperlink writer.");
                    }
                }
            }

            Add(features, "Data", "Tables", OfficeFeatureSupportLevel.Editable, tableCount, null,
                "Tables can be authored and inspected, including AutoFilter metadata.");
            Add(features, "Data", "Data validations", OfficeFeatureSupportLevel.Editable, dataValidationCount, null,
                "List, numeric, date, time, text-length, custom formula, prompt, and error metadata are editable.");
            Add(features, "Formatting", "Conditional formatting", OfficeFeatureSupportLevel.Editable, conditionalFormattingCount, null,
                "Standard and Office extension rules share one inspect, add, update, clone, reorder, remove, clear, and structural-remapping lifecycle; imported unknown markup is preserved, and PDF projection emits explicit approximation or omission diagnostics.");
            Add(features, "Visualization", "Charts", OfficeFeatureSupportLevel.PartiallyEditable, chartCount, null,
                "Common chart authoring and updates are supported, including stacked/100% stacked column/bar/line/area variants, 3-D area/line/column/bar/pie, pie-of-pie/bar-of-pie, radar, stock, surface charts, and native ChartEx funnel, waterfall, box-and-whisker, treemap, and sunburst layouts; imported mutation remains bounded.");
            Add(features, "Visualization", "PDF-unsupported charts", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnsupportedChartCount, null,
                "These charts can be authored or preserved in the workbook but are skipped by the first-party Excel-to-PDF chart snapshot renderer.",
                pdfUnsupportedChartDetails);
            Add(features, "Visualization", "PDF-unreadable charts", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnreadableChartCount, null,
                "These charts are present in the workbook but cannot be read into the first-party Excel-to-PDF chart snapshot model.",
                pdfUnreadableChartDetails);
            Add(features, "Visualization", "Pivot tables", OfficeFeatureSupportLevel.PartiallyEditable, pivotCount, null,
                "Source-range pivot creation and inspection are supported, including composable field configuration, filters, calculated fields, grouping metadata, shared-cache source updates, and native slicer/timeline views for supported fields; deeper Excel interoperability remains partial.");
            Add(features, "Visualization", "PDF-unrendered pivot tables", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnrenderedPivotCount, null,
                "These pivot tables store no output cells and have no pivot cache, so the first-party Excel-to-PDF path cannot calculate them. Pivots with stored output or a cache are printed.",
                pdfUnrenderedPivotDetails);
            Add(features, "Visualization", "Sparklines", OfficeFeatureSupportLevel.Editable, sparklineCount, null,
                "Line, column, and win/loss sparklines can be authored.");
            Add(features, "Visualization", "PDF-unrendered sparklines", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnrenderedSparklineCount, null,
                "Sparkline metadata is authored and preserved in worksheets, but the first-party Excel-to-PDF path does not render sparkline visuals.",
                pdfUnrenderedSparklineDetails);
            Add(features, "Collaboration", "Legacy comments", OfficeFeatureSupportLevel.PartiallyEditable, legacyCommentCount, null,
                "Legacy comments can be authored and inspected, including rich-text runs for authored comments.");
            Add(features, "Collaboration", "Threaded comments", OfficeFeatureSupportLevel.PartiallyEditable, threadedCommentPartCount, null,
                "Plain-text threaded comments and replies can be authored, inspected, updated, resolved, reopened, and removed while maintaining workbook person metadata; mentions and richer Microsoft 365 identity metadata remain preserve-only.",
                threadedCommentDetails);
            Add(features, "Media", "Images", OfficeFeatureSupportLevel.PartiallyEditable, imagePartCount, null,
                "Images can be inserted in common worksheet/header/footer scenarios; advanced drawing behaviors remain partial.");
            Add(features, "Media", "PDF-unsupported images", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnsupportedImageCount, null,
                "Worksheet images are present but are skipped by the first-party Excel-to-PDF image writer because their format is unsupported or they are native in-cell images.",
                pdfUnsupportedImageDetails);
            Add(features, "Media", "PDF-unrendered drawing shapes", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnrenderedDrawingShapeCount, null,
                "Unsupported worksheet drawing shapes or text boxes are skipped by the first-party Excel-to-PDF path.",
                pdfUnrenderedDrawingShapeDetails);
            Add(features, "Layout", "PDF-unsupported print areas", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnsupportedPrintAreaCount, null,
                "Worksheet print-area references cannot be exported as valid local A1 areas. Multiple valid areas are exported separately.",
                pdfUnsupportedPrintAreaDetails);
            Add(features, "Layout", "PDF-unsupported header/footer formatting", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnsupportedHeaderFooterFormattingCount, null,
                "Header or footer text uses formatting that is simplified by the first-party Excel-to-PDF path.",
                pdfUnsupportedHeaderFooterFormattingDetails);
            Add(features, "Compatibility", "OLE objects", OfficeFeatureSupportLevel.PartiallyEditable, oleObjectCount, null,
                "Embedded OLE payloads can be inventoried, hash-checked, extracted with byte limits, replaced, and removed; creating complete worksheet OLE presentation markup remains unsupported.", oleObjectDetails);
            Add(features, "Compatibility", "Form controls", OfficeFeatureSupportLevel.Preserved, formControlCount, null,
                "Form controls are preserve-only worksheet metadata.", formControlDetails);
            Add(features, "Compatibility", "External hyperlinks", OfficeFeatureSupportLevel.PartiallyEditable, externalHyperlinkCount, null,
                "Worksheet external hyperlinks can be authored and are rendered by PDF export when they target absolute URIs.",
                externalHyperlinkDetails);
            Add(features, "Compatibility", "PDF-unsupported hyperlinks", OfficeFeatureSupportLevel.PartiallyEditable, pdfUnsupportedHyperlinkCount, null,
                "These external hyperlinks are present but are skipped by the first-party Excel-to-PDF hyperlink writer.",
                pdfUnsupportedHyperlinkDetails);
            Add(features, "Compatibility", "Non-worksheet sheets", OfficeFeatureSupportLevel.Preserved, nonWorksheetSheetCount, null,
                "Chartsheets and other non-worksheet sheet parts are preserve-only and cannot be materialized by worksheet-only workflows.",
                nonWorksheetSheetDetails);

            var formulas = InspectFormulas();
            var pdfExportFormulas = formulas.Formulas
                .Where(formula => IsDefaultPdfExportedFormulaCell(formula, defaultPdfExportSheetsByName))
                .ToArray();
            bool hasWorkbookRecalculationRequest = formulas.Formulas.Count > 0 && HasWorkbookRecalculationRequest(workbookMarkup);
            bool hasPdfWorkbookRecalculationRequest = pdfExportFormulas.Length > 0 && HasWorkbookRecalculationRequest(workbookMarkup);
            Add(features, "Calculation", "Supported formulas", OfficeFeatureSupportLevel.PartiallyEditable, formulas.SupportedFormulas, null,
                "Simple supported formulas can be recalculated by OfficeIMO.");
            Add(features, "Calculation", "Unsupported formulas", OfficeFeatureSupportLevel.Preserved, formulas.UnsupportedFormulas, null,
                "Unsupported formulas are preserved and should be recalculated by Excel or read from cached values.");
            Add(features, "Calculation", "Missing formula caches", OfficeFeatureSupportLevel.Preserved, formulas.MissingCachedResults, null,
                "Formulas without cached results need OfficeIMO calculation support or Excel recalculation before cached-value reads are reliable.");
            Add(features, "Calculation", "Dirty formula caches", OfficeFeatureSupportLevel.PartiallyEditable, formulas.DirtyFormulas, null,
                "Dirty formulas have cached results that are explicitly awaiting recalculation before cached-value reads are reliable.",
                formulas.Formulas
                    .Where(formula => formula.IsDirty)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}")
                    .ToArray());
            Add(features, "Calculation", "Workbook recalculation requests", OfficeFeatureSupportLevel.Preserved, hasWorkbookRecalculationRequest ? 1 : 0, null,
                "The workbook requests full recalculation on open, so cached formula values should be refreshed before cached-value reads are trusted.",
                hasWorkbookRecalculationRequest ? DescribeWorkbookRecalculationRequest(workbookMarkup).ToArray() : Array.Empty<string>());
            Add(features, "Calculation", "PDF-missing formula caches", OfficeFeatureSupportLevel.Preserved, pdfExportFormulas.Count(formula => !formula.HasCachedValue), null,
                "Visible worksheet formulas without cached results need OfficeIMO calculation support or Excel recalculation before PDF export can trust cached values.",
                pdfExportFormulas
                    .Where(formula => !formula.HasCachedValue)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}")
                    .ToArray());
            Add(features, "Calculation", "PDF-dirty formula caches", OfficeFeatureSupportLevel.PartiallyEditable, pdfExportFormulas.Count(formula => formula.IsDirty), null,
                "Visible worksheet formulas with dirty cached results need recalculation before PDF export can trust cached values.",
                pdfExportFormulas
                    .Where(formula => formula.IsDirty)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}")
                    .ToArray());
            Add(features, "Calculation", "PDF-workbook recalculation requests", OfficeFeatureSupportLevel.Preserved, hasPdfWorkbookRecalculationRequest ? 1 : 0, null,
                "The workbook requests full recalculation on open while visible worksheet formulas are exported to PDF, so cached values should be refreshed first.",
                hasPdfWorkbookRecalculationRequest ? DescribeWorkbookRecalculationRequest(workbookMarkup).ToArray() : Array.Empty<string>());
            var formulaCalculationBlockers = formulas.Formulas
                .SelectMany(GetFormulaCalculationBlockers)
                .ToArray();
            Add(features, "Calculation", "Formula calculation blockers", OfficeFeatureSupportLevel.Preserved, formulaCalculationBlockers.Length, null,
                "These formula cells need Excel recalculation or broader evaluator support before OfficeIMO can calculate the workbook.",
                formulaCalculationBlockers);
            string[] formulaDependencyDetails = formulas.Formulas
                .Where(formula => formula.DependencyIssues.Count > 0)
                .Select(formula => $"{formula.SheetName}!{formula.CellReference}: {string.Join("; ", formula.DependencyIssues)}")
                .Concat(formulas.DependencyGraph.CircularReferences.Select(circular =>
                    $"Circular reference: {string.Join(" -> ", circular.References)}"))
                .ToArray();
            Add(features, "Calculation", "Formula dependency issues", OfficeFeatureSupportLevel.Preserved, formulas.DependencyIssueCount, null,
                "Formula dependencies need review before OfficeIMO calculation can be trusted; clean cached values remain usable when every formula cache is present and current.",
                formulaDependencyDetails);

            var allParts = EnumeratePackageParts(ReadInspectedPackageRootParts()).ToList();
            var vbaDetails = DescribePartsByUriOrContentType(allParts, "vbaProject");
            var slicerDetails = DescribeParts(allParts, IsNativeSlicerPackagePart);
            var timelineDetails = DescribeParts(allParts, IsNativeTimelinePackagePart);
            var slicerBindingMetadataDetails = DescribeParts(allParts, IsSlicerBindingMetadataPart);
            var timelineBindingMetadataDetails = DescribeParts(allParts, IsTimelineBindingMetadataPart);
            var externalLinkDetails = DescribePartsByUriOrContentType(allParts, "externalLink");
            IReadOnlyList<ExcelQueryBackedTableInfo> queryBackedTables = GetQueryBackedTables();
            HashSet<Uri> managedQueryPartUris = GetManagedQueryPartUris(queryBackedTables);
            var managedConnectionIds = new HashSet<uint>(queryBackedTables.Select(item => item.ConnectionId));
            ExcelPartRef nativeConnections = workbookPart.FirstPartOfKind(ExcelPartKind.Connections);
            List<OfficeXmlNode> nativeConnectionEntries = nativeConnections.Root.Children(spreadsheet, "connection").ToList();
            if (nativeConnectionEntries.Count > 0
                && nativeConnectionEntries.All(connection =>
                    connection.UInt32Attribute("id") is uint id && managedConnectionIds.Contains(id))) {
                managedQueryPartUris.Add(nativeConnections.Uri);
            }
            var connectionDetails = allParts
                .Where(part => !managedQueryPartUris.Contains(part.Uri))
                .Where(part => part.Uri.OriginalString.IndexOf("connection", StringComparison.OrdinalIgnoreCase) >= 0
                    || part.ContentType.IndexOf("connection", StringComparison.OrdinalIgnoreCase) >= 0
                    || part.Uri.OriginalString.IndexOf("queryTable", StringComparison.OrdinalIgnoreCase) >= 0
                    || part.ContentType.IndexOf("queryTable", StringComparison.OrdinalIgnoreCase) >= 0)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var customXmlDetails = DescribeParts(allParts, part =>
                part.Uri.OriginalString.IndexOf("/customXml/", StringComparison.OrdinalIgnoreCase) >= 0
                && !IsCombinedPivotInteractionMetadataPart(part));
            var embeddedPackageDetails = DescribePartsByUri(allParts, "/embeddings/");
            var signatureDetails = DescribePartsByUriOrContentType(allParts, "signature")
                .Concat(DescribePartsByUriOrContentType(allParts, "xmlsignatures"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (GetMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties).Root.Child(OfficeXmlNamespaces.ExtendedProperties, "DigSig").Exists) {
                signatureDetails.Add("Extended application properties contain digital signature metadata.");
            }
            var externalRelationshipDetails = DescribeExternalRelationships(allParts, includeHyperlinks: false)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            Add(features, "Compatibility", "VBA macros", OfficeFeatureSupportLevel.PartiallyEditable, vbaDetails.Count, null,
                "VBA projects can be attached, hash-checked, inspected, extracted with byte limits, and removed; OfficeIMO does not edit VBA source or sign macro projects.", vbaDetails);
            Add(features, "Compatibility", "Slicers", OfficeFeatureSupportLevel.PartiallyEditable, slicerDetails.Count, null,
                "Native slicer caches and worksheet views can be authored for supported PivotTable fields, inspected, removed, and structurally remapped; unsupported imported markup is preserved.", slicerDetails);
            Add(features, "Compatibility", "Timelines", OfficeFeatureSupportLevel.PartiallyEditable, timelineDetails.Count, null,
                "Native timeline caches and worksheet views can be authored for supported date-only PivotTable fields, inspected, removed, and structurally remapped; unsupported imported markup is preserved.", timelineDetails);
            Add(features, "Compatibility", "Slicer binding metadata", OfficeFeatureSupportLevel.Editable, slicerBindingMetadataDetails.Count, null,
                "OfficeIMO-owned pivot slicer binding metadata can be authored and read back, but it is not a native Excel slicer cache or UI object.", slicerBindingMetadataDetails);
            Add(features, "Compatibility", "Timeline binding metadata", OfficeFeatureSupportLevel.Editable, timelineBindingMetadataDetails.Count, null,
                "OfficeIMO-owned pivot timeline binding metadata can be authored and read back, but it is not a native Excel timeline cache or UI object.", timelineBindingMetadataDetails);
            Add(features, "Compatibility", "Query-backed tables", OfficeFeatureSupportLevel.PartiallyEditable, queryBackedTables.Count, null,
                "Native query-backed tables can be authored, inspected, refreshed transactionally through an explicit caller host and bounded security policy, detached, or converted to ordinary cells.",
                queryBackedTables.Select(item => $"{item.WorksheetName}!{item.Range}: {item.ConnectionName} -> {item.TableName}").ToArray());
            Add(features, "Compatibility", "External workbook links", OfficeFeatureSupportLevel.Preserved, externalLinkDetails.Count + externalRelationshipDetails.Count, null,
                "External relationships and workbook-link parts should be treated carefully during round trips.",
                externalLinkDetails.Concat(externalRelationshipDetails).ToArray());
            Add(features, "Compatibility", "Connections and query tables", OfficeFeatureSupportLevel.Preserved, connectionDetails.Count, null,
                "Connection and query-table parts outside the supported table binding remain preserve-only.", connectionDetails);
            Add(features, "Compatibility", "Custom XML parts", OfficeFeatureSupportLevel.Preserved, customXmlDetails.Count, null,
                "Custom XML parts are preserve-only package metadata.", customXmlDetails);
            Add(features, "Compatibility", "Digital signatures", OfficeFeatureSupportLevel.Preserved, signatureDetails.Count, null,
                "Digital signature parts are preserve-only package metadata.", signatureDetails);
            Add(features, "Compatibility", "Embedded packages", OfficeFeatureSupportLevel.PartiallyEditable, embeddedPackageDetails.Count, null,
                "Embedded package payloads can be inventoried, hash-checked, extracted with byte limits, replaced, and removed; complete visual OLE authoring remains unsupported.", embeddedPackageDetails);

            AddLegacyXlsImportFeatures(features);

            return new ExcelFeatureReport(features);
        }

        private void AddLegacyXlsImportFeatures(List<ExcelFeatureFinding> features) {
            if (SourceFormat != ExcelFileFormat.Xls) {
                return;
            }

            Add(features, "Compatibility", "Legacy XLS source", OfficeFeatureSupportLevel.Editable, 1, null,
                "Legacy binary XLS content was projected into the normal OfficeIMO Excel model. Saving writes Open XML .xlsx content; native .xls writing is not supported.");

            XlsImportDiagnostic[] warnings = _legacyXlsImportDiagnostics
                .Where(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Warning)
                .ToArray();
            Add(features, "Compatibility", "Legacy XLS import diagnostics", OfficeFeatureSupportLevel.Preserved, warnings.Length, null,
                "Legacy XLS import warnings should be reviewed before relying on full fidelity.",
                warnings.Select(FormatLegacyXlsDiagnostic).ToArray());

            Add(features, "Compatibility", "Legacy XLS unsupported features", OfficeFeatureSupportLevel.Unsupported, _legacyXlsUnsupportedFeatures.Length, null,
                "Some legacy XLS features were detected as unsupported import metadata and are not written to the converted .xlsx package.",
                _legacyXlsUnsupportedFeatures.Select(FormatLegacyXlsUnsupportedFeature).ToArray());

            Add(features, "Compatibility", "Legacy XLS preserved records", OfficeFeatureSupportLevel.Preserved, _legacyXlsPreservedFeatures.Length, null,
                "Preserve-only BIFF records were detected as import metadata but are not projected into the workbook model or written to converted output.",
                _legacyXlsPreservedFeatures.Select(FormatLegacyXlsPreservedFeature).ToArray());

            Add(features, "Compatibility", "Legacy XLS unsupported sheets", OfficeFeatureSupportLevel.Unsupported, _legacyXlsUnsupportedSheets.Length, null,
                "Some legacy XLS sheet entries were discovered but not projected as normal worksheets and are not written to the converted .xlsx package.",
                _legacyXlsUnsupportedSheets.Select(FormatLegacyXlsUnsupportedSheet).ToArray());

            Add(features, "Compatibility", "Legacy XLS chart sheets", OfficeFeatureSupportLevel.Preserved, _legacyXlsChartSheets.Length, null,
                "Legacy XLS chart sheets are decoded as import metadata, but are not projected as normal worksheets or written by native XLS save.",
                _legacyXlsChartSheets.Select(FormatLegacyXlsChartSheet).ToArray());

            Add(features, "Compatibility", "Legacy XLS compound features", OfficeFeatureSupportLevel.Preserved, _legacyXlsCompoundFeatures.Length, null,
                "Legacy XLS compound-container features are decoded as import metadata, but are not projected into the normal workbook package or written by native XLS save.",
                _legacyXlsCompoundFeatures.Select(FormatLegacyXlsCompoundFeature).ToArray());
        }

        private static string FormatLegacyXlsDiagnostic(XlsImportDiagnostic diagnostic) {
            string scope = diagnostic.SheetName == null ? "(workbook)" : diagnostic.SheetName;
            string detail = string.IsNullOrWhiteSpace(diagnostic.DetailCode) ? diagnostic.Code : diagnostic.DetailCode!;
            return $"{scope}: {diagnostic.Code} ({detail}) - {diagnostic.Message}";
        }

        private static string FormatLegacyXlsUnsupportedFeature(XlsUnsupportedFeature feature) {
            string scope = feature.SheetName == null ? "(workbook)" : feature.SheetName;
            string detail = string.IsNullOrWhiteSpace(feature.DetailCode) ? feature.Code : feature.DetailCode!;
            return $"{scope}: {feature.Kind} ({detail}) - {feature.Description}";
        }

        private static string FormatLegacyXlsPreservedFeature(XlsPreservedFeatureRecord feature) {
            string scope = feature.SheetName == null ? "(workbook)" : feature.SheetName;
            string detail = string.IsNullOrWhiteSpace(feature.DetailCode) ? feature.Code : feature.DetailCode!;
            return $"{scope}: {feature.Code} / {feature.Kind} ({detail}) - {feature.Description}";
        }

        private static string FormatLegacyXlsUnsupportedSheet(XlsUnsupportedSheet sheet) {
            return $"{sheet.Name}: {sheet.Kind} ({sheet.VisibilityName})";
        }

        private static string FormatLegacyXlsChartSheet(XlsChartSheet sheet) {
            return $"{sheet.Name}: ChartSheet ({sheet.VisibilityName})";
        }

        private static string FormatLegacyXlsCompoundFeature(XlsCompoundFeatureRecord feature) {
            return $"{feature.Kind}: Entries:{feature.Entries.Count}";
        }

        private static void Add(List<ExcelFeatureFinding> features, string category, string name, OfficeFeatureSupportLevel supportLevel, int count,
            string? scope, string note, IReadOnlyList<string>? details = null) {
            if (count <= 0 && supportLevel != OfficeFeatureSupportLevel.Editable) {
                return;
            }

            features.Add(new ExcelFeatureFinding(category, name, supportLevel, count, scope, note, details));
        }

        private static IEnumerable<ExcelPartRef> EnumeratePackageParts(IEnumerable<ExcelPartRef> rootParts) =>
            EnumerateReportParts(rootParts, part => part.Parts.Select(relationship => relationship.Part), part => part.Uri, new HashSet<Uri>());

        private static IEnumerable<ExcelPartRef> EnumeratePartAndChildren(ExcelPartRef part, HashSet<Uri> seen) =>
            EnumerateReportParts(new[] { part }, item => item.Parts.Select(relationship => relationship.Part), item => item.Uri, seen);

        private static int CountPartsByUri(IEnumerable<ExcelPartRef> parts, string uriFragment) {
            return parts.Count(part => part.Uri.OriginalString.IndexOf(uriFragment, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private static int CountPartsByUriOrContentType(IEnumerable<ExcelPartRef> parts, string fragment) {
            return parts.Count(part =>
                part.Uri.OriginalString.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0
                || part.ContentType.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private static List<string> DescribePartsByUri(IEnumerable<ExcelPartRef> parts, string uriFragment) {
            return parts
                .Where(part => part.Uri.OriginalString.IndexOf(uriFragment, StringComparison.OrdinalIgnoreCase) >= 0)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribePartsByUriOrContentType(IEnumerable<ExcelPartRef> parts, string fragment) {
            return parts
                .Where(part =>
                    part.Uri.OriginalString.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0
                    || part.ContentType.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribeParts(IEnumerable<ExcelPartRef> parts, Func<ExcelPartRef, bool> predicate) {
            ArgumentNullException.ThrowIfNull(predicate);

            return parts
                .Where(predicate)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribeExternalRelationships(IEnumerable<ExcelPartRef> parts, bool includeHyperlinks = true) {
            return parts
                .SelectMany(part => ReadExternalRelationships(part)
                    .Where(relationship => includeHyperlinks || !IsHyperlinkRelationship(relationship.Type))
                    .Select(relationship => $"{part.Uri}: {relationship.Id} -> {relationship.Target}"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static IEnumerable<string> GetFormulaCalculationBlockers(ExcelFormulaCellInfo formula) {
            foreach (string issue in formula.DependencyIssues) {
                if (issue.IndexOf("without a cached result", StringComparison.OrdinalIgnoreCase) >= 0) {
                    continue;
                }

                yield return $"{formula.SheetName}!{formula.CellReference}: {issue}";
            }

            if (!formula.IsSupportedByOfficeIMO && !IsMissingCacheOnlyFormulaCalculationGap(formula)) {
                string reason = string.IsNullOrWhiteSpace(formula.UnsupportedReason)
                    ? "Formula is outside OfficeIMO's lightweight evaluator support."
                    : formula.UnsupportedReason!;
                yield return $"{formula.SheetName}!{formula.CellReference}: {reason}";
            }
        }

        private static bool IsMissingCacheOnlyFormulaCalculationGap(ExcelFormulaCellInfo formula) {
            if (formula.DependencyIssues.Count == 0
                || formula.DependencyIssues.Any(issue => issue.IndexOf("without a cached result", StringComparison.OrdinalIgnoreCase) < 0)) {
                return false;
            }

            string reason = formula.UnsupportedReason ?? string.Empty;
            return reason.Length == 0
                || reason.IndexOf("Formula is outside OfficeIMO's lightweight evaluator support", StringComparison.OrdinalIgnoreCase) >= 0
                || reason.IndexOf("Formula uses supported function", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string DescribePart(ExcelPartRef part) {
            return $"{part.Uri} ({part.ContentType})";
        }

        /// <summary>
        /// Pivot tables print when their output is stored as worksheet cells, and the PDF
        /// exporter calculates the rest from the pivot cache. Only a pivot with neither
        /// stored output nor a cache stays unrendered.
        /// </summary>
        private static int CountPdfUnrenderablePivotTables(ExcelSheet sheet, ExcelPartRef worksheetPart) {
            var withoutCells = new HashSet<string>(sheet.GetPivotTablesWithoutRenderedCells(), StringComparer.Ordinal);
            int count = 0;
            foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Pivot)) {
                string? name = part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name;
                bool hasCells = name != null && !withoutCells.Contains(name);
                bool hasCache = part.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).ReadPivotXml<PivotXml.PivotCacheDefinition>() != null;
                if (!hasCells && !hasCache) count++;
            }

            return count;
        }
    }
}
