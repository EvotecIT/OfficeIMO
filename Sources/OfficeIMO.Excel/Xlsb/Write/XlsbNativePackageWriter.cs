using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;
using System.IO.Compression;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Rewrites the supported content of an existing XLSB package that changed since it was loaded while copying every other part.
    /// </summary>
    internal static partial class XlsbNativePackageWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string HyperlinkRelationshipSuffix = "/hyperlink";
        private static readonly DateTimeOffset ReproducibleEntryTime =
            new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);

        internal static byte[] Rewrite(
            ExcelDocument document,
            byte[] sourcePackageBytes,
            XlsbWorkbook sourceWorkbook, long maximumBytes = int.MaxValue, ExcelNativeCalculationPolicy calculation = default) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sourcePackageBytes);
            ArgumentNullException.ThrowIfNull(sourceWorkbook);

            var structure = new XlsbSheetStructure(document, sourceWorkbook);
            ThrowIfUnsupportedWorkbookMutation(document, sourceWorkbook, sourcePackageBytes, structure);
            ExcelSheet[] sheets = document.Sheets.ToArray();
            // A name can need a table and a table can need a name, so the names are settled again once it's known which content stays.
            XlsbKeptContent kept = XlsbKeptContent.Find(document, sourceWorkbook, structure.Names.HasMissing);
            if (!kept.IsEmpty) structure = new XlsbSheetStructure(document, sourceWorkbook, kept);
            var formulas = new XlsbFormulaWriteContext(document, sourceWorkbook, structure);
            structure.Names.Encode(formulas, structure.BindNames);
            var replacements = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            var deletions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var generatedTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var packageStream = new MemoryStream(sourcePackageBytes, writable: false))
            using (var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: false)) {
                byte[]? sourceStylesPart = null;
                if (!string.IsNullOrWhiteSpace(sourceWorkbook.StylesheetPartName)) {
                    ZipArchiveEntry sourceStylesEntry = FindEntry(archive, sourceWorkbook.StylesheetPartName!)
                        ?? throw new InvalidDataException($"The source XLSB styles part '{sourceWorkbook.StylesheetPartName}' is missing.");
                    sourceStylesPart = ReadEntry(sourceStylesEntry, (int)Math.Min(maximumBytes, sourceWorkbook.MaxPartBytes));
                }
                XlsbStylesheetRewritePlan stylesheetPlan = null!;
                // Formatting the rewrite can't encode is left out as a whole: the source style table stays, and cells that
                // would use the new formats keep their source format.
                bool keepsSourceStyles = false;
                if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Style, null,
                    () => stylesheetPlan = XlsbStylesheetRewritePlan.Create(document, sourceWorkbook, sourceStylesPart, maximumBytes))) {
                    stylesheetPlan = XlsbStylesheetRewritePlan.KeepSource(sourceWorkbook);
                    keepsSourceStyles = true;
                }
                if (stylesheetPlan.Replacement != null) {
                    replacements.Add(stylesheetPlan.PartName!, stylesheetPlan.Replacement);
                }

                if (!XlsbPackageDetector.TryFindWorkbookPart(archive, out string? workbookPart) || workbookPart == null)
                    throw new InvalidDataException("The source XLSB workbook part is missing.");
                byte[] ReadPart(string path) => XlsbNativePackageWriter.ReadPart(archive, path, sourceWorkbook.MaxPartBytes);
                structure.PreparePackage(document, workbookPart, archive.Entries.Select(entry => entry.FullName).ToArray(),
                    ReadPart(workbookPart), ReadPart(XlsbSheetStructure.RelationshipPartName(workbookPart)), ReadPart("[Content_Types].xml"), replacements, deletions, maximumBytes);
                CopyRenamedRelatedParts(document, sourceWorkbook, replacements);
                XlsbDocumentPropertyParts.ApplyToRewrite(document, sourceWorkbook, document.XlsbDocumentPropertiesSnapshot, ReadPart,
                    archive.Entries.Select(entry => entry.FullName).ToArray(), replacements, deletions);
                var textRuns = XlsbCellTextRuns.ForWorkbook(document, sourceWorkbook.Stylesheet);
                var relatedParts = new XlsbRewriteParts(document, sourceWorkbook, archive.Entries.Select(entry => entry.FullName).Concat(structure.PartNames.Values),
                    path => FindEntry(archive, path) is { } entry ? ReadEntry(entry, sourceWorkbook.MaxPartBytes) : null, replacements, deletions);
                foreach (string removed in structure.RemovedParts) relatedParts.Release(removed);
                // Notes and formatted cell text refer to fonts by position, after the workbook's own.
                OfficeXmlNode writtenStyles = sourceWorkbook.Stylesheet == null ? OfficeXmlNode.None
                    : keepsSourceStyles ? XlsbStylesheetProjector.Create(sourceWorkbook.Stylesheet).Root : ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document));
                XlsbRichTextFontTable? textFonts = writtenStyles.IsNone ? null : new XlsbRichTextFontTable(writtenStyles, textRuns);
                XlsbPivotCacheTable pivotCaches = XlsbPivotCacheTable.Create(document, relatedParts.Names, maximumBytes, CancellationToken.None, relatedParts, sourceWorkbook);
                XlsbFilterControlTable filterControls = XlsbFilterControlTable.Create(document, new XlsbFilterControlTable.Targets {
                    Tabs = structure.TabIds(),
                    PivotCaches = pivotCaches,
                    LeavesOutTables = sheet => kept.Contains(sheet.Name, XlsbWriteLoss.Codes.Table),
                    SourceSheet = formulas.SourceSheet
                }, relatedParts.Names, Math.Max(1, maximumBytes - pivotCaches.Size), relatedParts);
                var extensionFormats = new XlsbExtensionFormats(writtenStyles, sourceWorkbook.Stylesheet?.PartialDifferentialFormats);
                var richValues = new XlsbRichValueTable(document, sourceWorkbook, relatedParts);
                bool formulaCellsChanged = structure.Bindings.Count(static item => item.Original != null) != sourceWorkbook.Sheets.Count;
                foreach (var sheet in sheets) {
                    ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(sheet);
                    var binding = structure.Bindings.Single(item => item.Part == worksheetPart);
                    if (binding.Original == null) {
                        var newCells = XlsbWorksheetCellExtractor.ExtractNew(document, sheet, richValues, formulas, textFonts, textRuns,
                            dynamicArrayIndex: richValues.DynamicArrayIndex);
                        richValues.NoteDynamicArrays(newCells);
                        var hyperlinks = XlsbWorksheetHyperlinkPlan.Create(sheet, pruneOrphanedRelationships: true);
                        if (hyperlinks.Relationships.Count > 0) replacements[XlsbSheetStructure.RelationshipPartName(structure.PartNames[binding.Part.Name])] = hyperlinks.CreateRelationshipPart();
                        structure.NewCodeNames.TryGetValue(binding.Name, out string? codeName);
                        XlsbWorksheetPackageParts newParts = relatedParts.Open(structure.PartNames[binding.Part.Name],
                            hyperlinks.Relationships.Select(static relationship => relationship.Id), Array.Empty<string>());
                        XlsbWorksheetFeatureRecords newFeatures = XlsbWorksheetFeatureRecords.Create(
                            new XlsbWorksheetFeatureContext(document, sheet, formulas, newParts, textFonts) { PivotCaches = pivotCaches, FilterControls = filterControls, ExtensionFormats = extensionFormats });
                        relatedParts.Commit(newParts, Array.Empty<string>());
                        byte[] createdPart = XlsbWorksheetPartWriter.Create(sheet, newCells,
                            stylesheetPlan.CellFormatCount, hyperlinks.Records, maximumBytes: maximumBytes, codeName: codeName,
                            features: newFeatures);
                        replacements.Add(structure.PartNames[binding.Part.Name], ApplyFormulaCachePolicy(createdPart, calculation, maximumBytes));
                        continue;
                    }
                    XlsbSheet sourceSheet = sourceWorkbook.Sheets[binding.Original.NativeIndex];
                    string partName = sourceSheet.PartName
                        ?? throw new InvalidDataException($"The source XLSB worksheet '{sourceSheet.Name}' has no resolved package part.");
                    ZipArchiveEntry sourceEntry = FindEntry(archive, partName)
                        ?? throw new InvalidDataException($"The source XLSB worksheet part '{partName}' is missing.");
                    byte[] originalPart = ReadEntry(sourceEntry, (int)Math.Min(maximumBytes, sourceWorkbook.MaxPartBytes));
                    byte[] reboundPart = XlsbFormulaRecordRebinder.RebindPart(originalPart, structure.References, maximumBytes);
                    IReadOnlyList<XlsbWriteCell> cells = XlsbWorksheetCellExtractor.Extract(
                        document,
                        sheet,
                        sourceSheet,
                        stylesheetPlan.CellFormatCount, richValues, formulas, textRuns, richValues.DynamicArrayIndex, textFonts);
                    richValues.NoteDynamicArrays(cells);
                    XlsbMovedCellCheck.CheckWorksheet(document, sheet, sourceSheet, sourceWorkbook, textRuns, originalPart, ReadPart);
                    XlsbWorksheetLayoutRewrite layout = XlsbWorksheetLayoutRewrite.Create(sheet, sourceSheet, reboundPart, stylesheetPlan.CellFormatCount);
                    bool rewriteHyperlinks = !XlsbWorksheetHyperlinkProjector.Matches(sheet, sourceSheet);
                    string[] reservedRelationshipIds = sourceSheet.Relationships.Values
                        .Where(relationship => !relationship.Type.EndsWith(HyperlinkRelationshipSuffix, StringComparison.Ordinal))
                        .Select(relationship => relationship.Id)
                        .ToArray();
                    XlsbWorksheetHyperlinkPlan? hyperlinkPlan = null;
                    if (rewriteHyperlinks && !XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Hyperlink, sheet, () => hyperlinkPlan = XlsbWorksheetHyperlinkPlan.Create(
                            sheet,
                            pruneOrphanedRelationships: true,
                            reservedRelationshipIds))) {
                        rewriteHyperlinks = false;
                    }
                    byte[] rewrittenPart = XlsbWorksheetPartWriter.Rewrite(
                        reboundPart,
                        cells,
                        hyperlinkPlan?.Records ?? Array.Empty<XlsbGeneratedRecord>(),
                        rewriteHyperlinks, maximumBytes, layout);
                    var featureContext = new XlsbWorksheetFeatureContext(document, sheet, formulas, parts: null) { ExtensionFormats = extensionFormats };
                    rewrittenPart = XlsbRecordBlockEdit.Apply(rewrittenPart, layout.Edits.Concat(XlsbWorksheetFeatureRewritePlan.Create(featureContext, sourceSheet)).ToArray(), maximumBytes);
                    if (hyperlinkPlan != null && !hyperlinkPlan.RelationshipsMatch(sourceSheet)) {
                        string relationshipPartName = GetRelationshipPartName(partName);
                        int preservedRelationshipCount = sourceSheet.Relationships.Values.Count(relationship =>
                            !relationship.Type.EndsWith(HyperlinkRelationshipSuffix, StringComparison.Ordinal));
                        if (hyperlinkPlan.Relationships.Count == 0 && preservedRelationshipCount == 0) {
                            deletions.Add(relationshipPartName);
                        } else {
                            replacements[relationshipPartName] = hyperlinkPlan.CreateRelationshipPart(sourceSheet.Relationships);
                        }
                    }
                    IEnumerable<string> relationshipIds = sourceSheet.Relationships.Keys
                        .Concat(hyperlinkPlan?.Relationships.Select(static relationship => relationship.Id) ?? Enumerable.Empty<string>());
                    rewrittenPart = XlsbRecordBlockEdit.Apply(rewrittenPart, XlsbWorksheetPartsRewrite.Apply(relatedParts, document, sheet, sourceSheet,
                        sourceWorkbook, formulas, textFonts, pivotCaches, filterControls, workbookPart, relationshipIds, replacements, generatedTables), maximumBytes);
                    rewrittenPart = ApplyFormulaCachePolicy(rewrittenPart, calculation, maximumBytes);
                    rewrittenPart = ApplyTabSelection(rewrittenPart, TabSelectionFor(sheet), maximumBytes);
                    if (!originalPart.SequenceEqual(rewrittenPart)) {
                        replacements.Add(partName, rewrittenPart);
                        var before = XlsbWorksheetPartWriter.FindPositions(originalPart);
                        var after = XlsbWorksheetPartWriter.FindPositions(rewrittenPart);
                        formulaCellsChanged |= !before.Formulas.SetEquals(after.Formulas);
                        // The index holds byte offsets of the rows and cells.
                        if (before.End != after.End || !originalPart.Take(before.End).SequenceEqual(rewrittenPart.Take(after.End)))
                            relatedParts.RemovePositionList(partName, "xlBinaryIndex");
                    }
                    XlsbWorksheetCommentRewrite.Apply(document, sheet, sourceSheet, sourceWorkbook, textFonts, replacements);
                }
                foreach (var binding in structure.Bindings.Where(static item => item.Part.Kind == ExcelPartKind.Chartsheet)) {
                    string chartSheetPart = structure.PartNames[binding.Part.Name];
                    if (binding.Original == null) {
                        structure.NewCodeNames.TryGetValue(binding.Name, out string? codeName);
                        XlsbWorksheetPackageParts chartParts = relatedParts.Open(chartSheetPart, Array.Empty<string>(), Array.Empty<string>());
                        replacements.Add(chartSheetPart, XlsbChartSheetWriter.Create(binding.Part, binding.Name, chartParts, maximumBytes, codeName));
                        relatedParts.Commit(chartParts, Array.Empty<string>());
                        continue;
                    }
                    byte[] original = ReadPart(chartSheetPart);
                    byte[] chartSheet = XlsbChartSheetWriter.Rewrite(binding.Part, binding.Name, sourceWorkbook.Sheets[binding.Original.NativeIndex], original, relatedParts, maximumBytes);
                    if (!original.SequenceEqual(chartSheet)) replacements.Add(chartSheetPart, chartSheet);
                }
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.ThreadedComment, null, () => relatedParts.RewritePeople(document, workbookPart));
                if (textFonts is { AddedFonts.Count: > 0 }) {
                    replacements[stylesheetPlan.PartName!] = XlsbStylesheetRewritePlan.Create(document, sourceWorkbook, sourceStylesPart, maximumBytes,
                        textFonts.AddedFonts, keepsSourceStyles).Replacement!;
                }
                if (extensionFormats.HasAdditions) {
                    string stylesName = stylesheetPlan.PartName!;
                    replacements[stylesName] = extensionFormats.Apply(replacements.TryGetValue(stylesName, out byte[]? styles) ? styles : sourceStylesPart!, maximumBytes);
                }
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PackagePart, null, () => relatedParts.RewriteThemeAndMacros(document, workbookPart, structure.ReplacedVbaProject));
                // A change to retained custom XML parts is left out: the rewrite copies those from the source.
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PackagePart, null, () => document.ValidateNativeXlsbProjection());
                XlsbMovedCellCheck.CheckWorkbook(document, sourceWorkbook, structure.Names, new XlsbPackagePartReader(archive, new XlsbImportOptions { MaxPartBytes = sourceWorkbook.MaxPartBytes, MaxPackageBytes = sourceWorkbook.MaxPackageBytes }).ReadRelationships(workbookPart, CancellationToken.None).Values,
                    relationship => ReadPart(XlsbPackagePartReader.ResolveTarget(workbookPart, relationship.Target)));
                richValues.RewriteParts(relatedParts, workbookPart, ReadPart, replacements);
                formulas.AddedLinkIds = formulas.ExternalLinks.RewriteParts(relatedParts, sourceWorkbook, workbookPart);
                byte[] currentWorkbook = replacements.TryGetValue(workbookPart, out byte[]? replacementWorkbook) ? replacementWorkbook : ReadPart(workbookPart);
                byte[] completedWorkbook = XlsbWriteReservation.Rewrite(document, sourceWorkbook, RewriteWorkbookProtection(document, sourceWorkbook, RewriteDateSystemAndTheme(document, sourceWorkbook,
                    RewriteCalculationProperties(document, sourceWorkbook, filterControls.RewriteCaches(relatedParts, workbookPart,
                        pivotCaches.Rewrite(relatedParts, sourceWorkbook, workbookPart, formulas.CompleteWorkbook(currentWorkbook, maximumBytes), maximumBytes), maximumBytes), maximumBytes), maximumBytes), maximumBytes), maximumBytes);
                if (!ReferenceEquals(currentWorkbook, completedWorkbook)) replacements[workbookPart] = completedWorkbook;
                RebindTableFormulas(archive, structure, replacements, deletions, generatedTables, sourceWorkbook.MaxPartBytes, maximumBytes);
                if (formulaCellsChanged) relatedParts.RemovePositionList(workbookPart, "calcChain");
                // This list names the cells of real-time data and cube formulas by row, column and sheet position.
                int[] sheetOrder = structure.Bindings.Select(static item => item.Original?.NativeIndex ?? -1).ToArray();
                if (formulaCellsChanged || !sheetOrder.Take(sourceWorkbook.Sheets.Count).SequenceEqual(Enumerable.Range(0, sourceWorkbook.Sheets.Count)))
                    relatedParts.RemovePositionList(workbookPart, "volatileDependencies");
                relatedParts.Complete();
            }

            if (replacements.Count == 0 && deletions.Count == 0) return sourcePackageBytes;
            (int maxPartBytes, long maxPackageBytes) = GetRewriteLimits(sourceWorkbook, replacements);
            byte[] rewritten = RewritePackage(
                sourcePackageBytes,
                replacements,
                maxPartBytes,
                maxPackageBytes,
                deletions, maximumBytes);
            if (!XlsbPackageDetector.TryFindWorkbookPart(rewritten, out _)) {
                throw new InvalidDataException("The rewritten package no longer satisfies the XLSB package contract.");
            }

            // Re-read the result before exposing it so record framing, relationships, and projected cells are proven.
            XlsbWorkbookReader.Load(rewritten, XlsbImportOptions.ForWrittenPackage());
            return rewritten;
        }

        /// <summary>The limits the source was loaded under, widened by the parts written here: edits may outgrow them.</summary>
        private static (int MaxPartBytes, long MaxPackageBytes) GetRewriteLimits(XlsbWorkbook source, IReadOnlyDictionary<string, byte[]> replacements) {
            int part = source.MaxPartBytes;
            long written = 0;
            foreach (byte[] replacement in replacements.Values) {
                part = Math.Max(part, replacement.Length);
                written += replacement.Length;
            }
            return (part, source.MaxPackageBytes > long.MaxValue - written ? long.MaxValue : source.MaxPackageBytes + written);
        }

        /// <summary>
        /// The tab selection the document model holds for the primary window: the imported value, or what activation,
        /// hiding or the caller set since. Null when the sheet has no primary view, which leaves the record unchanged.
        /// </summary>
        private static bool? TabSelectionFor(ExcelSheet sheet) {
            OfficeXmlNode views = XlsbWorksheetMarkup.Child(XlsbWorksheetMarkup.Root(sheet), "sheetViews");
            foreach (OfficeXmlNode view in views.Children(Spreadsheet, "sheetView")) {
                if ((XlsbWorkbookMarkup.ReadUInt32(view, "workbookViewId") ?? 0U) == 0U) {
                    return XlsbWorkbookMarkup.ReadBoolean(view, "tabSelected") == true;
                }
            }
            return null;
        }

        /// <summary>Sets or clears fSelected (0x40 in the first flags byte) on the primary window's BrtBeginWsView.</summary>
        private static byte[] ApplyTabSelection(byte[] part, bool? selected, long maximumBytes) {
            if (!selected.HasValue) return part;
            const int BrtBeginWsView = 137;
            using var input = new MemoryStream(part, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            bool changed = false;
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            foreach (XlsbRecord record in records) {
                byte[] payload = record.Data;
                // iWbkView, the owning workbook window, ends the 30-byte view settings.
                if (record.Type == BrtBeginWsView && payload.Length >= 30 && BitConverter.ToUInt32(payload, 26) == 0U
                    && ((payload[0] & 0x40) != 0) != selected.Value) {
                    payload = (byte[])payload.Clone();
                    payload[0] = (byte)(selected.Value ? payload[0] | 0x40 : payload[0] & ~0x40);
                    changed = true;
                }
                XlsbRecordWriter.Write(output, record.Type, payload);
            }

            return changed ? output.ToArray() : part;
        }

        /// <summary>A single workbook view that sets only the active and first tab, which the rewrite carries over.</summary>
        private static bool HasOnlyActiveTabChanges(OfficeXmlNode views, XlsbWorkbookWindow? source) {
            OfficeXmlNode view = views.FirstChild;
            return !views.HasAttributes && view.Is(Spreadsheet, "workbookView") && view.NextSibling.IsNone
                && view.FirstChild.IsNone && (source?.Matches(view) ?? view.Attributes().All(attribute =>
                    attribute.NamespaceUri.Length == 0 && attribute.LocalName is "activeTab" or "firstSheet"));
        }

        private static void ThrowIfUnsupportedWorkbookMutation(
            ExcelDocument document,
            XlsbWorkbook sourceWorkbook,
            byte[] sourcePackageBytes, XlsbSheetStructure structure) {
            OfficeXmlNode workbook = XlsbWorkbookMarkup.Root(document);
            foreach (OfficeXmlNode element in workbook.Children()) {
                if (element.NamespaceId == Spreadsheet &&
                    (element.LocalName is "sheets" or "externalReferences" or XlsbWriteReservation.ElementName or "workbookPr" or "workbookProtection" or "definedNames" or "calcPr" or XlsbPivotCacheTable.ElementName
                    || element.LocalName == "extLst" && XlsbEditorMarkup.IsIgnorableWorkbookChild(element)
                    || element.LocalName == "bookViews"
                    && (ExcelDocument.IsNeutralWorkbookViews(element) || HasOnlyActiveTabChanges(element, sourceWorkbook.Window)))) continue;
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookElement, null, $"Native XLSB rewriting currently accepts cell-value edits only. Workbook metadata '{element.LocalName}' was modified; save as .xlsx.");
            }

            ValidateWorkbookProperties(document, sourceWorkbook);
            ValidateCalculationProperties(document, sourceWorkbook);
            using var packageStream = new MemoryStream(sourcePackageBytes, writable: false);
            using var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: false);
            if (archive.Entries.Any(entry => entry.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase))) {
                throw new NotSupportedException("Native XLSB rewriting is blocked because the source package is digitally signed. Rewriting worksheet parts would invalidate the signature.");
            }
        }

        private static void ValidateWorkbookProperties(ExcelDocument document, XlsbWorkbook sourceWorkbook) {
            OfficeXmlNode properties = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), "workbookPr");
            // The date system is always written (RewriteDateSystem): the cell serials already follow it, so leaving it out
            // would move every date.
            if (!XlsbWorkbookProperties.Matches(properties, sourceWorkbook)
                || XlsbCompatibilityVersionCodec.Find(XlsbWorkbookMarkup.Root(document)) != sourceWorkbook.CompatibilityVersion) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookProperty, null, "Native XLSB rewriting currently cannot change workbook properties. Save the workbook as .xlsx.");
            }
        }

        private static void ValidateCalculationProperties(ExcelDocument document, XlsbWorkbook sourceWorkbook) {
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Calculation, null, () => XlsbCalculationPropertiesWriter.Validate(XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbCalculationPropertiesProjector.ElementName)));
        }

        internal static byte[] RewritePackage(
            byte[] sourcePackageBytes,
            IReadOnlyDictionary<string, byte[]> replacements,
            int maxPartBytes,
            long maxPackageBytes) => RewritePackage(
                sourcePackageBytes,
                replacements,
                maxPartBytes,
                maxPackageBytes,
                deletions: null);

        internal static byte[] RewritePackage(
            byte[] sourcePackageBytes,
            IReadOnlyDictionary<string, byte[]> replacements,
            int maxPartBytes,
            long maxPackageBytes,
            ISet<string>? deletions, long maximumBytes = int.MaxValue) {
            ArgumentNullException.ThrowIfNull(sourcePackageBytes);
            ArgumentNullException.ThrowIfNull(replacements);

            var normalizedReplacements = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, byte[]> replacement in replacements) {
                string normalizedName = NormalizePartName(replacement.Key);
                if (replacement.Value == null) {
                    throw new ArgumentException($"Replacement package part '{normalizedName}' has no content.", nameof(replacements));
                }
                if (normalizedReplacements.ContainsKey(normalizedName)) {
                    throw new ArgumentException($"Replacement package part '{normalizedName}' is duplicated.", nameof(replacements));
                }
                normalizedReplacements.Add(normalizedName, replacement.Value);
            }
            var normalizedDeletions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (deletions != null) {
                foreach (string deletion in deletions) {
                    string normalizedName = NormalizePartName(deletion);
                    if (normalizedReplacements.ContainsKey(normalizedName)) {
                        throw new ArgumentException($"Package part '{normalizedName}' cannot be replaced and deleted in the same rewrite.", nameof(deletions));
                    }
                    normalizedDeletions.Add(normalizedName);
                }
            }

            using var sourceStream = new MemoryStream(sourcePackageBytes, writable: false);
            using var sourceArchive = new ZipArchive(sourceStream, ZipArchiveMode.Read, leaveOpen: false);
            using var destinationStream = new ExcelMemoryLimitStream(maximumBytes);
            long decompressedBytes = 0;
            byte[] buffer = new byte[81920];
            var writtenReplacements = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var destinationArchive = new ZipArchive(destinationStream, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipArchiveEntry sourceEntry in sourceArchive.Entries) {
                    if (string.IsNullOrEmpty(sourceEntry.Name)) continue;
                    string normalizedName = NormalizePartName(sourceEntry.FullName);
                    if (normalizedDeletions.Contains(normalizedName)) continue;
                    ZipArchiveEntry destinationEntry = destinationArchive.CreateEntry(normalizedName, CompressionLevel.Optimal);
                    try { destinationEntry.LastWriteTime = sourceEntry.LastWriteTime; } catch (ArgumentOutOfRangeException) { }
                    using Stream output = destinationEntry.Open();
                    if (normalizedReplacements.TryGetValue(normalizedName, out byte[]? replacement)) {
                        writtenReplacements.Add(normalizedName);
                        ChargeRewriteBytes(
                            normalizedName,
                            replacement.Length,
                            maxPartBytes,
                            maxPackageBytes,
                            ref decompressedBytes);
                        output.Write(replacement, 0, replacement.Length);
                    } else {
                        if (sourceEntry.Length > maxPartBytes) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", maxPartBytes, message: $"The XLSB package part '{normalizedName}' declares {sourceEntry.Length} decompressed bytes, exceeding the configured rewrite limit of {maxPartBytes} bytes.");
                        }
                        using Stream input = sourceEntry.Open();
                        int partBytes = 0;
                        while (true) {
                            int read = input.Read(buffer, 0, buffer.Length);
                            if (read == 0) break;
                            ChargeRewriteBytes(
                                normalizedName,
                                read,
                                maxPartBytes,
                                maxPackageBytes,
                                ref decompressedBytes,
                                ref partBytes);
                            output.Write(buffer, 0, read);
                        }
                    }
                }

                foreach (KeyValuePair<string, byte[]> replacement in normalizedReplacements) {
                    if (writtenReplacements.Contains(replacement.Key)) continue;
                    ZipArchiveEntry destinationEntry = destinationArchive.CreateEntry(replacement.Key, CompressionLevel.Optimal);
                    destinationEntry.LastWriteTime = ReproducibleEntryTime;
                    ChargeRewriteBytes(
                        replacement.Key,
                        replacement.Value.Length,
                        maxPartBytes,
                        maxPackageBytes,
                        ref decompressedBytes);
                    using Stream output = destinationEntry.Open();
                    output.Write(replacement.Value, 0, replacement.Value.Length);
                }
            }

            return destinationStream.ToArray();
        }

        private static string GetRelationshipPartName(string sourcePartName) {
            string source = NormalizePartName(sourcePartName);
            int separator = source.LastIndexOf('/');
            string directory = separator < 0 ? string.Empty : source.Substring(0, separator + 1);
            string fileName = separator < 0 ? source : source.Substring(separator + 1);
            return directory + "_rels/" + fileName + ".rels";
        }

        internal static string NormalizePartName(string partName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(partName);
            string normalized = partName.Replace('\\', '/').TrimStart('/');
            if (normalized.EndsWith("/", StringComparison.Ordinal)
                || normalized.Split('/').Any(segment => segment.Length == 0 || segment == "." || segment == "..")) {
                throw new InvalidDataException($"The package part name '{partName}' is not safe.");
            }
            return normalized;
        }

        private static void ChargeRewriteBytes(
            string partName,
            int bytes,
            int maxPartBytes,
            long maxPackageBytes,
            ref long decompressedBytes) {
            int partBytes = 0;
            ChargeRewriteBytes(
                partName,
                bytes,
                maxPartBytes,
                maxPackageBytes,
                ref decompressedBytes,
                ref partBytes);
        }

        private static void ChargeRewriteBytes(
            string partName,
            int bytes,
            int maxPartBytes,
            long maxPackageBytes,
            ref long decompressedBytes,
            ref int partBytes) {
            if (bytes < 0 || partBytes > maxPartBytes - bytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", maxPartBytes, message: $"The XLSB package part '{partName}' exceeds the configured rewrite limit of {maxPartBytes} bytes while decompressing.");
            }
            if (decompressedBytes > maxPackageBytes - bytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPackageBytes", maxPackageBytes, message: $"The XLSB package exceeds the configured aggregate rewrite limit of {maxPackageBytes} bytes while decompressing.");
            }

            partBytes += bytes;
            decompressedBytes += bytes;
        }

        internal static byte[] ReadPart(ZipArchive archive, string path, int maxBytes) =>
            ReadEntry(FindEntry(archive, path) ?? throw new InvalidDataException("Missing XLSB package part: " + path), maxBytes);

        private static byte[] ReadEntry(ZipArchiveEntry entry, int maxBytes) {
            if (entry.Length > maxBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", maxBytes, message: $"The XLSB worksheet part '{entry.FullName}' exceeds the supported rewrite limit of {maxBytes} bytes.");
            }

            using Stream input = entry.Open();
            using var output = new MemoryStream(checked((int)entry.Length));
            byte[] buffer = new byte[81920];
            while (true) {
                int read = input.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                if (output.Length + read > maxBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", maxBytes, message: $"The XLSB worksheet part '{entry.FullName}' exceeds the supported rewrite limit of {maxBytes} bytes while decompressing.");
                }
                output.Write(buffer, 0, read);
            }

            return output.ToArray();
        }

        private static ZipArchiveEntry? FindEntry(ZipArchive archive, string partName) {
            return archive.Entries.FirstOrDefault(entry =>
                string.Equals(entry.FullName.Replace('\\', '/'), partName.Replace('\\', '/'), StringComparison.OrdinalIgnoreCase));
        }
    }
}
