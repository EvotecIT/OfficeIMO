using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;
using System.IO.Compression;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Creates a new, first-party XLSB package from the supported workbook subset.</summary>
    internal static partial class XlsbNewPackageWriter {
        private static readonly DateTimeOffset ReproducibleEntryTime =
            new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);

        internal static void Write(
            ExcelDocument document,
            Stream destination,
            bool useSharedStrings = false,
            CancellationToken cancellationToken = default, long maximumBytes = int.MaxValue) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("The XLSB destination must be writable.", nameof(destination));

            ExcelSheet[] sheets = document.Sheets.ToArray();
            ValidateWorkbook(document, sheets);
            var markup = new WorkbookMarkup(document);
            OfficeXmlNode stylesheet = ReadStylesheet(document, cancellationToken);
            if (stylesheet.IsNone) stylesheet = DefaultStylesheet();
            byte[] stylesPart = null!;
            int cellFormatCount = 0;
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Style, null,
                () => stylesPart = XlsbStylesheetPartWriter.Create(stylesheet, out cellFormatCount, maximumBytes))) {
                // Formatting the stylesheet can't encode is left out as a whole; cells and rows fall back to the default format.
                stylesheet = DefaultStylesheet();
                stylesPart = XlsbStylesheetPartWriter.Create(stylesheet, out cellFormatCount, maximumBytes);
            }
            var richText = new XlsbRichTextFontTable(stylesheet, XlsbCellTextRuns.ForWorkbook(document));
            long remainingBytes = maximumBytes - stylesPart.Length;
            var worksheetParts = new byte[sheets.Length][];
            var extensionFormats = new XlsbExtensionFormats(stylesheet);
            var hyperlinkPlans = new XlsbWorksheetHyperlinkPlan[sheets.Length];
            var packageParts = new XlsbWorksheetPackageParts[sheets.Length];
            // Related parts copied from the workbook (drawings, charts, media) must not take the names of fixed parts.
            var partNames = new XlsbPartNameAllocator(Enumerable.Range(0, sheets.Length).Select(WorksheetPartName)
                .Concat(new[] { "xl/workbook.bin", "xl/styles.bin", "xl/sharedStrings.bin", "xl/theme/theme1.xml" }));
            XlsbSharedStringTable? sharedStrings = useSharedStrings ? new XlsbSharedStringTable() : null;
            // CreateWorkbookRelationships numbers its own ids from rId1: worksheets, styles, shared strings and theme.
            var workbookParts = new XlsbWorksheetPackageParts("xl/workbook.bin", partNames,
                Enumerable.Range(1, sheets.Length + 3).Select(static number => "rId" + number.ToString(System.Globalization.CultureInfo.InvariantCulture)));
            var codeNames = new Dictionary<string, string>(StringComparer.Ordinal);
            byte[]? vbaProject = XlsbWorkbookRelatedPartWriter.AddDocumentModules(document, codeNames);
            XlsbTabOrder tabs = WriteChartSheets(document, sheets, workbookParts, codeNames, Math.Max(1, remainingBytes), cancellationToken);
            remainingBytes -= workbookParts.Parts.Sum(static part => part.Content.LongLength);
            XlsbNewWorkbookFormulaContext formulas = CreateFormulaContext(document, sheets, markup.DefinedNames);
            bool hasDynamicArrays = false;
            var richValues = new XlsbRichValueTable(document);
            XlsbPivotCacheTable pivotCaches = XlsbPivotCacheTable.Create(document, partNames, Math.Max(1, remainingBytes), cancellationToken);
            remainingBytes -= pivotCaches.Size;
            var filterControls = XlsbFilterControlTable.Create(document, new XlsbFilterControlTable.Targets {
                Tabs = sheets.Select((sheet, index) => (ExcelPartRef.WorksheetForMetadata(sheet).Name, Tab: (uint)tabs.Position(index) + 1U)).ToDictionary(static item => item.Name, static item => item.Tab, StringComparer.Ordinal),
                PivotCaches = pivotCaches,
                Stylesheet = stylesheet,
                LeavesOutTables = formulas.LeavesOutTables
            }, partNames, Math.Max(1, remainingBytes));
            remainingBytes -= filterControls.Size;
            for (int index = 0; index < sheets.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                IReadOnlyList<XlsbWriteCell> cells = XlsbWorksheetCellExtractor.ExtractNew(document, sheets[index], richValues, formulas, richText);
                hasDynamicArrays |= cells.Any(static cell => cell.CellMetadataIndex != 0U);
                ExcelSheet sheet = sheets[index];
                if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Hyperlink, sheet, () => hyperlinkPlans[index] = XlsbWorksheetHyperlinkPlan.Create(sheet))) {
                    hyperlinkPlans[index] = XlsbWorksheetHyperlinkPlan.Empty;
                }
                packageParts[index] = new XlsbWorksheetPackageParts(WorksheetPartName(index), partNames,
                    hyperlinkPlans[index].Relationships.Select(relationship => relationship.Id));
                XlsbWorksheetFeatureRecords features = XlsbWorksheetFeatureRecords.Create(
                    new XlsbWorksheetFeatureContext(document, sheets[index], formulas, packageParts[index], richText) { PivotCaches = pivotCaches, FilterControls = filterControls, ExtensionFormats = extensionFormats });
                if (XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Style)) {
                    cells = cells.Select(static cell => cell.WithDefaultFormat()).ToArray();
                }
                XlsbWriteCell? invalidStyle = cells.FirstOrDefault(cell => cell.StyleIndex >= cellFormatCount);
                if (invalidStyle != null) {
                    throw new NotSupportedException($"Native XLSB generation found cell {sheets[index].Name}!R{invalidStyle.Row}C{invalidStyle.Column} with missing style index {invalidStyle.StyleIndex}.");
                }
                worksheetParts[index] = XlsbWorksheetPartWriter.Create(
                    sheets[index],
                    cells,
                    cellFormatCount,
                    hyperlinkPlans[index].Records,
                    sharedStrings, Math.Max(1, remainingBytes), codeNames.TryGetValue(sheets[index].Name, out string? codeName) ? codeName : null, features);
                remainingBytes -= worksheetParts[index].LongLength;
                if (remainingBytes < 0) throw ExcelDocument.CreatePackageMaterializationLimitException("Native XLSB intermediate parts exceed the in-memory save limit.");
            }

            // The font table was built on the stylesheet actually written, the default one when formatting was left out, so
            // the fonts that note and cell runs added belong in it either way.
            if (richText.AddedFonts.Count != 0) {
                // Rich runs reference fonts appended after the workbook's own collection.
                remainingBytes += stylesPart.Length;
                stylesPart = XlsbStylesheetPartWriter.Create(stylesheet, out _, Math.Max(1, remainingBytes), richText.AddedFonts);
                remainingBytes -= stylesPart.Length;
            }
            if (extensionFormats.HasAdditions) {
                remainingBytes += stylesPart.Length;
                stylesPart = extensionFormats.Apply(stylesPart, Math.Max(1, remainingBytes));
                remainingBytes -= stylesPart.Length;
            }
            ArraySegment<byte>? sharedStringsPart = sharedStrings?.CreatePart(cancellationToken, Math.Max(1, remainingBytes));
            XlsbWorkbookRelatedPartWriter.Append(ExcelPartRef.Workbook(document), workbookParts, vbaProject);
            formulas.ExternalLinkIds = formulas.ExternalLinks.AppendParts(workbookParts);
            IReadOnlyList<XlsbGeneratedRecord> pivotCacheList = pivotCaches.AppendParts(workbookParts);
            IReadOnlyList<XlsbGeneratedRecord> filterControlLists = filterControls.AppendCaches(workbookParts);
            richValues.AppendParts(workbookParts, hasDynamicArrays);
            // A save that collects loss refuses here, before the first byte reaches the destination, or reports what it left out.
            ExcelBinaryWriteLoss.Current?.Complete();
            WritePackage(document, destination, sheets, stylesPart, worksheetParts, hyperlinkPlans, packageParts, workbookParts, sharedStringsPart, formulas, markup, pivotCacheList, filterControlLists, tabs);
        }

        /// <summary>Adds the chart sheets to the workbook's parts. One whose drawing can't be written is left out with its tab.</summary>
        private static XlsbTabOrder WriteChartSheets(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, XlsbWorksheetPackageParts workbookParts,
            IReadOnlyDictionary<string, string> codeNames, long maximumBytes, CancellationToken cancellationToken) {
            var relationships = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((string name, _, ExcelPartRef sheet) in XlsbTabOrder.Read(document)) {
                if (sheet.Kind != ExcelPartKind.Chartsheet) continue;
                cancellationToken.ThrowIfCancellationRequested();
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.PackagePart, null, () => {
                    string partName = workbookParts.Names.Next("xl/chartsheets/sheet", ".bin");
                    var parts = new XlsbWorksheetPackageParts(partName, workbookParts.Names, Array.Empty<string>());
                    var part = new XlsbGeneratedPart(partName, XlsbChartSheetWriter.ContentType, XlsbChartSheetWriter.Create(sheet, name, parts, maximumBytes, codeNames.TryGetValue(name, out string? codeName) ? codeName : null));
                    part.Relationships.AddRange(parts.Relationships);
                    workbookParts.AddPart(part);
                    foreach (XlsbGeneratedPart related in parts.Parts) workbookParts.AddPart(related);
                    relationships.Add(sheet.Name, workbookParts.AddRelationship(XlsbChartSheetWriter.RelationshipType, partName));
                });
            }
            return new XlsbTabOrder(document, sheets, relationships);
        }

        private static OfficeXmlNode DefaultStylesheet() =>
            ExcelStylesheet.Parse(Encoding.UTF8.GetBytes(ExcelDocument.CreatedStylesXml(null))).Root;

        /// <summary>The workbook settings the package carries, without those the save leaves out.</summary>
        private readonly struct WorkbookMarkup {
            internal WorkbookMarkup(ExcelDocument document) {
                OfficeXmlNode root = XlsbWorkbookMarkup.Root(document);
                // Settings the record can't hold are reported one by one; the others are still written.
                Properties = XlsbWorkbookMarkup.Child(root, XlsbWorkbookProperties.ElementName);
                Reservation = Kept(root, XlsbWriteReservation.ElementName, XlsbWriteLoss.Codes.WriteReservation).Exists ? XlsbWriteReservation.FromMarkup(root) : null;
                Views = Kept(root, XlsbWorkbookViewWriter.ElementName, XlsbWriteLoss.Codes.WorkbookView);
                Protection = Kept(root, XlsbWorkbookProtectionProjector.ElementName, XlsbWriteLoss.Codes.WorkbookProtection);
                DefinedNames = XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.DefinedName) ? OfficeXmlNode.None : root;
                Calculation = Kept(root, XlsbCalculationPropertiesProjector.ElementName, XlsbWriteLoss.Codes.Calculation);
            }

            internal OfficeXmlNode Properties { get; }
            internal XlsbWriteReservation? Reservation { get; }
            internal OfficeXmlNode Views { get; }
            internal OfficeXmlNode Protection { get; }
            /// <summary>The workbook element whose names are written, or none when the collection is left out.</summary>
            internal OfficeXmlNode DefinedNames { get; }
            internal OfficeXmlNode Calculation { get; }

            private static OfficeXmlNode Kept(OfficeXmlNode root, string name, string code) =>
                XlsbWriteLoss.Omits(null, code) ? OfficeXmlNode.None : XlsbWorkbookMarkup.Child(root, name);
        }

        private static string WorksheetPartName(int index) =>
            "xl/worksheets/sheet" + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".bin";

        private static OfficeXmlNode ReadStylesheet(ExcelDocument document, CancellationToken cancellationToken) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(workbook, cancellationToken);
            if (workbook.ProcessesMarkupCompatibility) ExcelStylesheet.ValidateCompatibility(stylesheet, cancellationToken);
            return stylesheet;
        }

        internal static bool TryWriteDirectTabular(
            ExcelDocument document,
            ExcelDirectTabularSource source,
            Stream destination,
            CancellationToken cancellationToken,
            bool useSharedStrings = false,
            long? sharedStringLimit = null) {
            long maximumSharedStringBytes = sharedStringLimit ?? ExcelSaveOptions.DefaultMaxInMemoryPackageBytes;
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(source);
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("The XLSB destination must be writable.", nameof(destination));
            // Property edits are written by the general package writer.
            if (document.HasPackagePropertiesDirty || document.HasCustomDocumentPropertiesDirty) return false;

            ExcelSheet? sheet = document.GetOrCreateDeferredDirectTabularSheet(source.SheetName);
            if (sheet == null) {
                return false;
            }
            ExcelSheet[] sheets = [sheet];

            ValidateDirectTabularWorkbook(document, sheets, source.SheetName);
            cancellationToken.ThrowIfCancellationRequested();
            // Keep date cells and workbook metadata on the same policy for this save.
            ExcelDateSystem dateSystem = document.DateSystem;
            XlsbSharedStringTable? sharedStrings = useSharedStrings ? new XlsbSharedStringTable() : null;
            if (!XlsbDirectTabularPlan.CanCapture(source)) {
                return TryWriteStagedDirectTabularPackage(document, dateSystem, sheet, source, destination,
                    sharedStrings, maximumSharedStringBytes, cancellationToken);
            }

            // Freeze a flat source as a compressed package before publishing to an
            // ordinary memory destination. Other streams keep their existing path.
            if (destination.GetType() == typeof(MemoryStream)
                && destination.Length == 0 && destination.Position == 0
                && !cancellationToken.CanBeCanceled && document.Execution.OnTiming == null
                && ExcelDocument.HasFlatTabularSnapshot(source.Rows)) {
                return TryWriteStagedDirectTabularPackage(document, dateSystem, sheet, source, destination,
                    sharedStrings, maximumSharedStringBytes, cancellationToken, pooledSnapshot: true);
            }

            XlsbDirectTabularPlan? plan = null;
            try {
                if (!XlsbDirectTabularPlan.TryCreate(dateSystem, sheet, source, sharedStrings, cancellationToken, out plan)) return false;

                // Validate temporal styles and shared strings before touching the destination.
                byte[] stylesPart = XlsbStylesheetPartWriter.CreateForNewWorkbook(ReadStylesheet(document, cancellationToken), out _);
                ArraySegment<byte>? sharedStringsPart = sharedStrings?.CreatePart(cancellationToken, maximumSharedStringBytes);
                cancellationToken.ThrowIfCancellationRequested();
                if (destination.CanSeek) destination.Seek(0, SeekOrigin.Begin);
                WriteDirectTabularPackage(dateSystem, destination, source.SheetName, stylesPart,
                    sharedStringsPart, CreateThemeWriter(ExcelPartRef.Workbook(document).Theme), plan, cancellationToken);
                if (destination.CanSeek) destination.SetLength(destination.Position);
                return true;
            } finally {
                plan?.Dispose();
            }
        }

        private static bool TryWriteStagedDirectTabularPackage(
            ExcelDocument document,
            ExcelDateSystem dateSystem,
            ExcelSheet sheet,
            ExcelDirectTabularSource source,
            Stream destination,
            XlsbSharedStringTable? sharedStrings,
            long maximumSharedStringBytes,
            CancellationToken cancellationToken,
            bool pooledSnapshot = false) {
            // Staging the compressed package preserves the read-once input contract
            // without retaining a complete uncompressed BIFF12 worksheet.
            using Stream package = pooledSnapshot
                ? new XlsbPackageBuffer()
                : new MemoryStream(XlsbWorksheetPartWriter.EstimateDirectWorksheetCapacity(source));
            using (ExcelPackageArchive archive = ExcelPackageArchive.Create(package, ReproducibleEntryTime.DateTime)) {
                using (Stream output = archive.OpenEntry("xl/worksheets/sheet1.bin", CompressionLevel.Fastest,
                    pooledSnapshot && source.Rows.RowCount >= 4096 && document.Execution.AllowsBackgroundProcessing)) {
                    if (!XlsbWorksheetPartWriter.TryWriteDirectTabular(
                        dateSystem, sheet, source, output, cancellationToken, sharedStrings)) return false;
                }

                // Dates can add styles and text can populate the shared-string table
                // while emitting rows. Finalize every dependent part before publication.
                byte[] stylesPart = XlsbStylesheetPartWriter.CreateForNewWorkbook(ReadStylesheet(document, cancellationToken), out _);
                ArraySegment<byte>? sharedStringsPart = sharedStrings?.CreatePart(cancellationToken, maximumSharedStringBytes);
                cancellationToken.ThrowIfCancellationRequested();
                WriteDirectTabularWorkbookEntries(archive, dateSystem, source.SheetName,
                    stylesPart != null, sharedStringsPart.HasValue, CreateThemeWriter(ExcelPartRef.Workbook(document).Theme));
                if (stylesPart != null) archive.WriteEntry("xl/styles.bin", stylesPart, CompressionLevel.Fastest);
                if (sharedStringsPart.HasValue) archive.WriteEntry("xl/sharedStrings.bin", sharedStringsPart.Value, CompressionLevel.Fastest);
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (pooledSnapshot && (destination is OfficeLimitedWriteStream limited ? limited.Inner : destination) is MemoryStream memory && memory.Capacity < package.Length) {
                memory.Capacity = checked((int)package.Length);
            }
            if (destination.CanSeek) destination.Seek(0, SeekOrigin.Begin);
            if (package is XlsbPackageBuffer buffered) {
                buffered.WriteTo(destination);
            } else {
                destination.Write(((MemoryStream)package).GetBuffer(), 0, checked((int)package.Length));
            }
            if (destination.CanSeek) destination.SetLength(destination.Position);
            return true;
        }

        /// <summary>Emits the same native tabular package from a captured owned worksheet.</summary>
        internal static void WriteOwnedTabular(Stream destination, ExcelDateSystem dateSystem, string sheetName,
            byte[] stylesPart, byte[] themePart, XlsbSharedStringTable? sharedStrings, XlsbDirectTabularPlan plan,
            long maximumSharedStringBytes, CancellationToken cancellationToken) {
            ArraySegment<byte>? sharedStringsPart = sharedStrings?.CreatePart(cancellationToken, maximumSharedStringBytes);
            WriteDirectTabularPackage(dateSystem, destination, sheetName, stylesPart, sharedStringsPart,
                stream => stream.Write(themePart, 0, themePart.Length), plan, cancellationToken);
        }

        private static Action<Stream>? CreateThemeWriter(ExcelPartRef theme) =>
            theme.IsNone ? null : stream => ExcelDocument.WritePackagePartRoot(theme, stream);

        private static void WriteDirectTabularPackage(
            ExcelDateSystem dateSystem,
            Stream destination,
            string sheetName,
            byte[]? stylesPart,
            ArraySegment<byte>? sharedStringsPart,
            Action<Stream>? writeTheme,
            XlsbDirectTabularPlan plan,
            CancellationToken cancellationToken) {
            using (ExcelPackageArchive archive = ExcelPackageArchive.Create(destination, ReproducibleEntryTime.DateTime)) {
                WriteDirectTabularWorkbookEntries(archive, dateSystem, sheetName,
                    stylesPart != null, sharedStringsPart.HasValue, writeTheme);
                using (Stream output = archive.OpenEntry("xl/worksheets/sheet1.bin", CompressionLevel.Fastest)) {
                    XlsbWorksheetPartWriter.WriteDirectTabular(output, plan, cancellationToken);
                }
                if (stylesPart != null) archive.WriteEntry("xl/styles.bin", stylesPart, CompressionLevel.Fastest);
                if (sharedStringsPart.HasValue) archive.WriteEntry("xl/sharedStrings.bin", sharedStringsPart.Value, CompressionLevel.Fastest);
            }
        }

        private static void WriteDirectTabularWorkbookEntries(
            ExcelPackageArchive archive,
            ExcelDateSystem dateSystem,
            string sheetName,
            bool hasStyles,
            bool hasSharedStrings,
            Action<Stream>? writeTheme) {
            archive.WriteEntry("[Content_Types].xml", CreateContentTypes(worksheetCount: 1, hasStyles: hasStyles, hasSharedStrings: hasSharedStrings, hasTheme: writeTheme != null), CompressionLevel.Fastest);
            archive.WriteEntry("_rels/.rels", RootRelationships, CompressionLevel.Fastest);
            archive.WriteEntry("xl/workbook.bin", XlsbWorkbookPartWriter.CreateDirectTabular(
                sheetName,
                dateSystem == ExcelDateSystem.NineteenFour), CompressionLevel.Fastest);
            archive.WriteEntry("xl/_rels/workbook.bin.rels", CreateWorkbookRelationships(worksheetCount: 1, hasStyles: hasStyles, hasSharedStrings: hasSharedStrings, hasTheme: writeTheme != null), CompressionLevel.Fastest);
            if (writeTheme == null) return;
            using Stream output = archive.OpenEntry("xl/theme/theme1.xml", CompressionLevel.Fastest);
            writeTheme(output);
        }

        private static void WritePackage(
            ExcelDocument document,
            Stream destination,
            IReadOnlyList<ExcelSheet> sheets,
            byte[]? stylesPart,
            IReadOnlyList<byte[]> worksheetParts,
            IReadOnlyList<XlsbWorksheetHyperlinkPlan> hyperlinkPlans,
            IReadOnlyList<XlsbWorksheetPackageParts> packageParts,
            XlsbWorksheetPackageParts workbookParts,
            ArraySegment<byte>? sharedStringsPart,
            XlsbNewWorkbookFormulaContext formulas,
            WorkbookMarkup markup,
            IReadOnlyList<XlsbGeneratedRecord> pivotCaches,
            IReadOnlyList<XlsbGeneratedRecord> filterControls,
            XlsbTabOrder tabs) {
            ExcelPartRef theme = ExcelPartRef.Workbook(document).Theme;
            XlsbDocumentPropertyParts documentProperties = XlsbDocumentPropertyParts.Capture(document);
            using var positionReportingDestination = destination.CanSeek
                ? null
                : new OfficePositionReportingWriteStream(destination);
            Stream packageDestination = positionReportingDestination ?? destination;
            using (var archive = new ZipArchive(packageDestination, ZipArchiveMode.Create, leaveOpen: true)) {
                WriteEntry(archive, "[Content_Types].xml", CreateContentTypes(sheets.Count, stylesPart != null, sharedStringsPart.HasValue, theme.Exists, documentProperties,
                    packageParts.SelectMany(parts => parts.Parts).Concat(workbookParts.Parts)));
                WriteEntry(archive, "_rels/.rels", documentProperties.CreateRootRelationships("xl/workbook.bin"));
                documentProperties.WriteEntries((name, content) => WriteEntry(archive, name, content));
                WriteEntry(archive, "xl/workbook.bin", XlsbWorkbookPartWriter.Create(
                    sheets,
                    tabs,
                    document.DateSystem == ExcelDateSystem.NineteenFour,
                    markup.Reservation,
                    markup.Properties,
                    markup.Views,
                    markup.Protection,
                    markup.Calculation,
                    XlsbCompatibilityVersionCodec.Find(XlsbWorkbookMarkup.Root(document)),
                    pivotCaches,
                    filterControls,
                    formulas));
                WriteEntry(archive, "xl/_rels/workbook.bin.rels", CreateWorkbookRelationships(sheets.Count, stylesPart != null, sharedStringsPart.HasValue, theme.Exists,
                    workbookParts.Relationships));
                WriteGeneratedParts(archive, workbookParts.Parts);
                WriteTheme(archive, theme, CompressionLevel.Optimal);
                for (int index = 0; index < worksheetParts.Count; index++) {
                    WriteEntry(archive, WorksheetPartName(index), worksheetParts[index]);
                    if (hyperlinkPlans[index].Relationships.Count != 0 || packageParts[index].Relationships.Count != 0) {
                        WriteEntry(
                            archive,
                            XlsbWorksheetPackageParts.RelationshipPartName(WorksheetPartName(index)),
                            hyperlinkPlans[index].CreateRelationshipPart(packageParts[index].RelationshipsById()));
                    }
                    WriteGeneratedParts(archive, packageParts[index].Parts);
                }
                if (stylesPart != null) WriteEntry(archive, "xl/styles.bin", stylesPart);
                if (sharedStringsPart.HasValue) WriteEntry(archive, "xl/sharedStrings.bin", sharedStringsPart.Value);
            }
        }

        private static void WriteGeneratedParts(ZipArchive archive, IReadOnlyList<XlsbGeneratedPart> parts) {
            foreach (XlsbGeneratedPart part in parts) {
                WriteEntry(archive, part.PartName, part.Content);
                if (part.Relationships.Count != 0) {
                    WriteEntry(archive, XlsbWorksheetPackageParts.RelationshipPartName(part.PartName),
                        XlsbWorksheetPackageParts.CreateRelationshipPart(part.Relationships));
                }
            }
        }

        // MS-XLSB 2.1.7.52 uses the ordinary DrawingML XML theme part. Preserve
        // it on every writer path; theme-linked style colors must keep their palette.
        private static void WriteTheme(ZipArchive archive, ExcelPartRef theme, CompressionLevel compression) {
            if (theme.IsNone) return;
            ZipArchiveEntry entry = archive.CreateEntry("xl/theme/theme1.xml", compression);
            entry.LastWriteTime = ReproducibleEntryTime;
            using Stream output = entry.Open();
            ExcelDocument.WritePackagePartRoot(theme, output);
        }

        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private static readonly (string Name, string Label)[] WorkbookElements = {
            (XlsbWriteReservation.ElementName, "write reservation"), ("workbookPr", "workbook properties"), ("workbookProtection", "workbook protection"),
            ("bookViews", "workbook views"), ("sheets", "worksheet collections"),
            ("externalReferences", "external reference collections"), ("definedNames", "defined-name collections"), ("calcPr", "calculation properties"),
            (XlsbPivotCacheTable.ElementName, "pivot cache collections")
        };

        private static void ValidateWorkbook(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets) {
            if (sheets.Count == 0) {
                throw new NotSupportedException("Native XLSB generation requires at least one worksheet.");
            }

            ExcelPartRef part = ExcelPartRef.Workbook(document);
            OfficeXmlNode workbook = part.Root;
            // The package carries only the workbook settings below, so anything else is left out (or refused) as a whole.
            foreach (var element in WorkbookElements) {
                if (workbook.Children(Spreadsheet, element.Name).Count > 1)
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookElement, null, $"Native XLSB generation does not support multiple {element.Label} elements.");
            }
            if (ExcelDocument.HasMiscellaneousPartChildren(workbook))
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookElement, null, "Native XLSB generation does not support miscellaneous workbook markup.");
            foreach (OfficeXmlNode child in workbook.Children()) {
                if (XlsbEditorMarkup.IsIgnorableWorkbookChild(child)) continue;
                if (child.NamespaceId != Spreadsheet || !WorkbookElements.Any(element => element.Name == child.LocalName))
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookElement, null, $"Native XLSB generation does not yet support workbook metadata '{child.LocalName}'.");
            }

            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.WorkbookView, null,
                () => XlsbWorkbookViewWriter.Validate(workbook.Child(Spreadsheet, XlsbWorkbookViewWriter.ElementName), Math.Max(sheets.Count, XlsbTabOrder.Read(document).Count())));
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.WorkbookProtection, null,
                () => XlsbWorkbookProtectionWriter.Write(Stream.Null, workbook.Child(Spreadsheet, XlsbWorkbookProtectionProjector.ElementName)));
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.WriteReservation, null, () => XlsbWriteReservation.FromMarkup(workbook));
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DefinedName, null,
                () => XlsbDefinedNameWriter.ValidateCollection(workbook.Child(Spreadsheet, XlsbDefinedNameProjector.CollectionName)));
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Calculation, null,
                () => XlsbCalculationPropertiesWriter.Validate(workbook.Child(Spreadsheet, XlsbCalculationPropertiesProjector.ElementName)));

            foreach (string message in XlsbWorkbookProperties.FindUnsupported(workbook.Child(Spreadsheet, XlsbWorkbookProperties.ElementName)))
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookProperty, null, message);

            ValidateWorkbookParts(part, carriesRelatedParts: true);
        }

        private static void ValidateWorkbookParts(ExcelPartRef workbook, bool carriesRelatedParts) {
            if (workbook.HasExternalRelationships) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.ExternalLink, null, "Native XLSB generation does not yet support external workbook relationships.");
            }

            ExcelPartRef[] themes = workbook.PartsOfKind(ExcelPartKind.Theme).ToArray();
            if (themes.Length > 1) throw new NotSupportedException("Native XLSB generation supports at most one workbook theme.");
            if (themes.Length == 1 && (themes[0].Root.IsNone || ExcelDocument.HasPartRelationships(themes[0]))) {
                throw new NotSupportedException("Native XLSB generation requires a standalone DrawingML workbook theme without related parts.");
            }

            RichValueParts richValues = RichValueParts.Find(workbook);
            foreach (var relationship in workbook.Parts) {
                ExcelPartRef part = relationship.Part;
                string? type = part.NormalizedRelationshipType;
                if (part.Kind is ExcelPartKind.Worksheet or ExcelPartKind.Theme
                    || type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sharedStrings"
                    || type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "styles"
                    || type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "calcChain"
                    || carriesRelatedParts && (part.Kind == ExcelPartKind.Chartsheet || XlsbWorkbookRelatedPartWriter.Carries(richValues, part))) continue;
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.PackagePart, null, $"Native XLSB generation does not yet support workbook part '{part.ContentType}'.");
            }
        }

        /// <summary>
        /// Settles which defined names and tables the save keeps, before the first formula refers to one of them by position.
        /// A name the format can't hold is left out alone, together with the names that depend on it.
        /// </summary>
        private static XlsbNewWorkbookFormulaContext CreateFormulaContext(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, OfficeXmlNode workbook) {
            IReadOnlyList<XlsbDefinedNameSource> names = XlsbDefinedNameWriter.Read(workbook, sheets), all = names;
            XlsbExternalLinkTable links = XlsbExternalLinkTable.Create(document);
            while (true) {
                HashSet<string> leftOutTables = LeftOutTableSheets(document, sheets, names, links, all.Except(names));
                var probe = new XlsbNewWorkbookFormulaContext(document, sheets, names, links, leftOutTables, all.Except(names));
                var kept = names.Where(name => XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DefinedName, null,
                    () => XlsbDefinedNameWriter.Validate(name, sheets, probe))).ToArray();
                if (kept.Length == names.Count) return new XlsbNewWorkbookFormulaContext(document, sheets, names, links, leftOutTables, all.Except(names));
                names = kept;
            }
        }

        /// <summary>
        /// Worksheets whose tables a collecting save will leave out. Formulas are encoded before the table writer runs, so
        /// a formula that names one of those tables must not resolve it: it's left out with its cached value instead.
        /// </summary>
        private static HashSet<string> LeftOutTableSheets(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, IReadOnlyList<XlsbDefinedNameSource> names,
            XlsbExternalLinkTable links, IEnumerable<XlsbDefinedNameSource> leftOutNames) {
            var leftOut = new HashSet<string>(StringComparer.Ordinal);
            if (!XlsbWriteLoss.Collecting) return leftOut;
            // A calculated column can name a table on another worksheet, so repeat until no more tables drop out.
            bool changed = true;
            while (changed) {
                changed = false;
                var probe = new XlsbNewWorkbookFormulaContext(document, sheets, names, links, leftOut, leftOutNames);
                for (int index = 0; index < sheets.Count; index++) {
                    ExcelSheet sheet = sheets[index];
                    if (leftOut.Contains(sheet.Name)) continue;
                    var parts = new XlsbWorksheetPackageParts(WorksheetPartName(index), new XlsbPartNameAllocator(), Array.Empty<string>());
                    try {
                        XlsbWorksheetTableWriter.Create(new XlsbWorksheetFeatureContext(document, sheet, probe, parts));
                    } catch (NotSupportedException) {
                        changed |= leftOut.Add(sheet.Name);
                    }
                }
            }
            return leftOut;
        }

        private static void ValidateDirectTabularWorkbook(
            ExcelDocument document,
            IReadOnlyList<ExcelSheet> sheets,
            string sheetName) {
            if (sheets.Count != 1 || !string.Equals(sheets[0].Name, sheetName, StringComparison.Ordinal)) {
                throw new NotSupportedException("Native XLSB direct tabular generation requires exactly one matching worksheet.");
            }
            ExcelPartRef part = ExcelPartRef.Workbook(document);
            OfficeXmlNode workbook = part.Root;
            if (ExcelDocument.HasMiscellaneousPartChildren(workbook))
                throw new NotSupportedException("Native XLSB direct tabular generation requires default workbook metadata.");
            foreach (OfficeXmlNode child in workbook.Children()) {
                if (child.Is(Spreadsheet, "sheets")
                    || child.Is(Spreadsheet, "bookViews") && ExcelDocument.IsNeutralWorkbookViews(child)
                    || child.Is(Spreadsheet, "workbookPr") && ExcelDocument.HasOnlyDateSystemWorkbookProperties(child)) continue;
                throw new NotSupportedException("Native XLSB direct tabular generation requires default workbook metadata.");
            }
            ValidateWorkbookParts(part, carriesRelatedParts: false);
        }

        private static string CreateContentTypes(int worksheetCount, bool hasStyles, bool hasSharedStrings, bool hasTheme,
            XlsbDocumentPropertyParts? documentProperties = null, IEnumerable<XlsbGeneratedPart>? generatedParts = null) {
            var builder = new StringBuilder(512 + worksheetCount * 120);
            builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            builder.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            builder.Append("<Default Extension=\"bin\" ContentType=\"application/vnd.ms-excel.sheet.binary.macroEnabled.main\"/>");
            builder.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            for (int index = 0; index < worksheetCount; index++) {
                builder.Append("<Override PartName=\"/xl/worksheets/sheet");
                builder.Append((index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
                builder.Append(".bin\" ContentType=\"application/vnd.ms-excel.worksheet\"/>");
            }
            if (hasStyles) {
                builder.Append("<Override PartName=\"/xl/styles.bin\" ContentType=\"application/vnd.ms-excel.styles\"/>");
            }
            if (hasSharedStrings) {
                builder.Append("<Override PartName=\"/xl/sharedStrings.bin\" ContentType=\"application/vnd.ms-excel.sharedStrings\"/>");
            }
            if (hasTheme) builder.Append("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
            documentProperties?.AppendContentTypeOverrides(builder);
            foreach (XlsbGeneratedPart part in generatedParts ?? Enumerable.Empty<XlsbGeneratedPart>()) {
                builder.Append("<Override PartName=\"/");
                builder.Append(System.Security.SecurityElement.Escape(part.PartName));
                builder.Append("\" ContentType=\"");
                builder.Append(System.Security.SecurityElement.Escape(part.ContentType));
                builder.Append("\"/>");
            }
            builder.Append("</Types>");
            return builder.ToString();
        }

        private static string CreateWorkbookRelationships(int worksheetCount, bool hasStyles, bool hasSharedStrings, bool hasTheme,
            IReadOnlyList<XlsbPackageRelationship>? related = null) {
            var builder = new StringBuilder(256 + worksheetCount * 180);
            builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            builder.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int index = 0; index < worksheetCount; index++) {
                string number = (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                builder.Append("<Relationship Id=\"rId");
                builder.Append(number);
                builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet");
                builder.Append(number);
                builder.Append(".bin\"/>");
            }
            if (hasStyles) {
                builder.Append("<Relationship Id=\"rId");
                builder.Append((worksheetCount + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
                builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.bin\"/>");
            }
            if (hasSharedStrings) {
                builder.Append("<Relationship Id=\"rId");
                builder.Append((worksheetCount + (hasStyles ? 2 : 1)).ToString(System.Globalization.CultureInfo.InvariantCulture));
                builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.bin\"/>");
            }
            if (hasTheme) {
                builder.Append("<Relationship Id=\"rId");
                builder.Append((worksheetCount + (hasStyles ? 1 : 0) + (hasSharedStrings ? 1 : 0) + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
                builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>");
            }
            foreach (XlsbPackageRelationship relationship in related ?? Array.Empty<XlsbPackageRelationship>()) {
                builder.Append("<Relationship Id=\"").Append(System.Security.SecurityElement.Escape(relationship.Id))
                    .Append("\" Type=\"").Append(System.Security.SecurityElement.Escape(relationship.Type))
                    .Append("\" Target=\"").Append(System.Security.SecurityElement.Escape(relationship.Target)).Append("\"/>");
            }
            builder.Append("</Relationships>");
            return builder.ToString();
        }

        private static void WriteEntry(ZipArchive archive, string name, string content) {
            WriteEntry(archive, name, content, CompressionLevel.Optimal);
        }

        private static void WriteEntry(
            ZipArchive archive,
            string name,
            string content,
            CompressionLevel compressionLevel) {
            WriteEntry(
                archive,
                name,
                new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(content),
                compressionLevel);
        }

        private static void WriteEntry(ZipArchive archive, string name, byte[] content) {
            WriteEntry(archive, name, content, CompressionLevel.Optimal);
        }

        private static void WriteEntry(
            ZipArchive archive,
            string name,
            byte[] content,
            CompressionLevel compressionLevel) {
            ZipArchiveEntry entry = archive.CreateEntry(name, compressionLevel);
            entry.LastWriteTime = ReproducibleEntryTime;
            using Stream output = entry.Open();
            output.Write(content, 0, content.Length);
        }

        private static void WriteEntry(ZipArchive archive, string name, ArraySegment<byte> content) {
            WriteEntry(archive, name, content, CompressionLevel.Optimal);
        }

        private static void WriteEntry(
            ZipArchive archive,
            string name,
            ArraySegment<byte> content,
            CompressionLevel compressionLevel) {
            byte[] buffer = content.Array ?? throw new ArgumentException("The package part must have a backing buffer.", nameof(content));
            ZipArchiveEntry entry = archive.CreateEntry(name, compressionLevel);
            entry.LastWriteTime = ReproducibleEntryTime;
            using Stream output = entry.Open();
            output.Write(buffer, content.Offset, content.Count);
        }

        private const string RootRelationships =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.bin\"/>" +
            "</Relationships>";
    }
}
