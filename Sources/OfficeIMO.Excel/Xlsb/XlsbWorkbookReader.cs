using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.NameRecords;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Styles;
using System.IO.Compression;

namespace OfficeIMO.Excel.Xlsb {
    /// <summary>Reads workbook metadata and worksheet values from BIFF12 package parts.</summary>
    internal static partial class XlsbWorkbookReader {
        private const int BrtRowHdr = 0;
        private const int BrtCellBlank = 1;
        private const int BrtCellRk = 2;
        private const int BrtCellError = 3;
        private const int BrtCellBool = 4;
        private const int BrtCellReal = 5;
        private const int BrtCellSt = 6;
        private const int BrtCellIsst = 7;
        private const int BrtFmlaString = 8;
        private const int BrtFmlaNum = 9;
        private const int BrtFmlaBool = 10;
        private const int BrtFmlaError = 11;
        private const int BrtName = 39;
        private const int BrtCellRString = 62;
        private const int BrtColInfo = 60;
        private const int BrtBeginSheet = 129;
        private const int BrtEndSheet = 130;
        private const int BrtBeginBook = 131;
        private const int BrtEndBook = 132;
        private const int BrtBeginSheetData = 145;
        private const int BrtEndSheetData = 146;
        private const int BrtWsProp = 147;
        private const int BrtWsDim = 148;
        private const int BrtBeginWsViews = 133;
        private const int BrtEndWsViews = 134;
        private const int BrtBeginWsView = 137;
        private const int BrtEndWsView = 138;
        private const int BrtSel = 152;
        private const int BrtPane = 151;
        private const int BrtWbProp = 153;
        private const int BrtBeginBundleShs = 143;
        private const int BrtEndBundleShs = 144;
        private const int BrtBundleSh = 156;
        private const int BrtBookView = 158;
        private const int BrtCalcProp = 157;
        private const int BrtBeginSst = 159;
        private const int BrtEndSst = 160;
        private const int BrtBeginAFilter = 161;
        private const int BrtEndAFilter = 162;
        private const int BrtBeginFilterColumn = 163;
        private const int BrtEndFilterColumn = 164;
        private const int BrtBeginFilters = 165;
        private const int BrtEndFilters = 166;
        private const int BrtFilter = 167;
        private const int BrtSstItem = 19;
        private const int BrtMergeCell = 176;
        private const int BrtBeginMergeCells = 177;
        private const int BrtEndMergeCells = 178;
        private const int BrtBeginColInfos = 390;
        private const int BrtEndColInfos = 391;
        private const int BrtMargins = 476;
        private const int BrtPrintOptions = 477;
        private const int BrtPageSetup = 478;
        private const int BrtBeginHeaderFooter = 479;
        private const int BrtEndHeaderFooter = 480;
        private const int BrtWsFmtInfo = 485;
        private const int BrtHLink = 494;
        private const int BrtBookProtection = 534;
        private const int BrtSheetProtection = 535;
        private const int BrtBookProtectionIso = 677;
        private const int BrtSheetProtectionIso = 678;
        private const int BrtBeginExternals = 353;
        private const int BrtEndExternals = 354;
        private const int BrtBeginPivotCacheIDs = 384;
        private const int BrtEndPivotCacheIDs = 385;
        private const int BrtBeginPivotCacheID = 386;
        private const int BrtEndPivotCacheID = 387;
        private const int BrtSupBookSrc = 355;
        private const int BrtSupSelf = 357;
        private const int BrtSupSame = 358;
        private const int BrtExternSheet = 362;
        private const int BrtSupAddin = 667;

        private const string WorksheetRelationshipSuffix = "/worksheet";
        private const string SharedStringsRelationshipSuffix = "/sharedStrings";
        private const string StylesRelationshipSuffix = "/styles";
        private const string HyperlinkRelationshipSuffix = "/hyperlink";
        private const int MaximumHyperlinkLocationLengthExclusive = 2_084;
        private const int MaximumHyperlinkTooltipLengthExclusive = 256;

        /// <summary>
        /// Reads an XLSB package. Untrusted sources pass the package security check first
        /// (see <c>ExcelDocument.LoadXlsbFromNormalFlow</c>); reloads of packages this library
        /// wrote keep the policy the source was accepted under.
        /// </summary>
        internal static XlsbWorkbook Load(byte[] packageBytes, XlsbImportOptions? options = null) {
            ArgumentNullException.ThrowIfNull(packageBytes);
            XlsbImportOptions resolved = options ?? new XlsbImportOptions();
            resolved.Validate();
            CancellationToken cancellationToken = resolved.CancellationToken;

            if (!XlsbPackageDetector.TryFindWorkbookPart(packageBytes, int.MaxValue, out string? workbookPartName)
                || string.IsNullOrWhiteSpace(workbookPartName)) {
                throw new InvalidDataException("The package does not contain a canonical XLSB workbook part.");
            }

            var workbook = new XlsbWorkbook(
                (byte[])packageBytes.Clone(),
                resolved.MaxPartBytes,
                resolved.MaxPackageBytes, resolved.MaxRecordCount);
            using var packageStream = new MemoryStream(packageBytes, writable: false);
            using var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: false);
            var parts = new XlsbPackagePartReader(archive, resolved);
            var recordBudget = new XlsbRecordReadBudget(resolved.MaxRecordCount);
            IReadOnlyDictionary<string, XlsbPackageRelationship> relationships = parts.ReadRelationships(workbookPartName!, cancellationToken);
            IReadOnlyList<string> sharedStrings = ReadSharedStrings(parts, workbookPartName!, relationships,
                resolved, workbook, recordBudget);
            workbook.Stylesheet = ReadStyles(parts, workbookPartName!, relationships, resolved,
                workbook, recordBudget);
            ParseWorkbookPart(parts.ReadPart(workbookPartName!, cancellationToken), workbookPartName!, resolved, workbook,
                recordBudget);
            ReadExternalLinks(parts, workbookPartName!, relationships, resolved, workbook, recordBudget);
            ReadPivotCaches(parts, workbookPartName!, relationships, resolved, workbook, recordBudget);

            if (workbook.Sheets.Count == 0) {
                throw new InvalidDataException("The XLSB workbook contains no worksheet bundle records.");
            }

            if (workbook.Sheets.Count > resolved.MaxWorksheets) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxWorksheets", resolved.MaxWorksheets, message: $"The XLSB workbook contains {workbook.Sheets.Count} worksheets, exceeding the configured limit of {resolved.MaxWorksheets}.");
            }

            int totalCells = 0;
            int totalRowDefinitions = 0;
            int totalMergedRanges = 0;
            int totalHyperlinks = 0;
            var pendingTableFormulas = new List<XlsbTablePartReader.PendingFormula>();
            for (int sheetIndex = 0; sheetIndex < workbook.Sheets.Count; sheetIndex++) {
                XlsbSheet worksheet = workbook.Sheets[sheetIndex];
                cancellationToken.ThrowIfCancellationRequested();
                if (!relationships.TryGetValue(worksheet.RelationshipId, out XlsbPackageRelationship? relationship)
                    || relationship.IsExternal
                    || !(relationship.Type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
                        || relationship.Type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet")) {
                    throw new InvalidDataException($"The XLSB worksheet '{worksheet.Name}' refers to missing or invalid relationship '{worksheet.RelationshipId}'.");
                }

                string sheetPartName = XlsbPackagePartReader.ResolveTarget(workbookPartName!, relationship.Target);
                worksheet.PartName = sheetPartName;
                worksheet.Relationships = parts.ReadRelationships(sheetPartName, cancellationToken);
                if (relationship.Type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet") {
                    worksheet.IsChartSheet = true;
                    continue;
                }
                // Tables are read before any cell so formulas can name them by their workbook-wide ids.
                ReadTables(parts, worksheet, sheetIndex, resolved, workbook, recordBudget, pendingTableFormulas);
            }
            XlsbTablePartReader.ResolveFormulas(pendingTableFormulas, workbook);
            // Defined-name formulas can use structured references, so they are decoded after the tables.
            ResolveDefinedNames(resolved, workbook, workbookPartName!);
            foreach (XlsbTable table in workbook.Tables.Values.Where(table => table.HasUnsupportedContent)) {
                workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-table-partial", OfficeDiagnosticSeverity.Warning,
                    $"Projected table '{table.DisplayName}' while keeping records outside the supported table subset in its native part.", table.PartName));
            }

            ReadCellMetadata(parts, workbookPartName!, relationships, resolved, workbook, recordBudget);
            foreach (XlsbSheet worksheet in workbook.Sheets) {
                cancellationToken.ThrowIfCancellationRequested();
                string sheetPartName = worksheet.PartName!;
                IReadOnlyDictionary<string, XlsbPackageRelationship> worksheetRelationships = worksheet.Relationships;
                if (worksheet.IsChartSheet) {
                    ReadChartSheet(parts, sheetPartName, worksheet, resolved, workbook, recordBudget);
                    continue;
                }
                ParseWorksheetPart(
                    parts.ReadPart(sheetPartName, cancellationToken),
                    sheetPartName,
                    worksheet,
                    worksheetRelationships,
                    sharedStrings,
                    resolved,
                    workbook,
                    recordBudget,
                    ref totalCells,
                    ref totalRowDefinitions,
                    ref totalMergedRanges,
                    ref totalHyperlinks);
                ReadComments(parts, sheetPartName, worksheet, resolved, workbook, recordBudget);
                ReadPivotTables(parts, worksheet, resolved, workbook, recordBudget);
                ReadWorksheetDrawingGraph(parts, sheetPartName, worksheet, resolved, workbook);
                ReadPrinterSettings(parts, sheetPartName, worksheet, resolved, workbook);
                ReadHeaderPictures(parts, sheetPartName, worksheet, resolved, workbook);
                ReadLinkedParts(parts, sheetPartName, worksheetRelationships, Write.XlsbThreadedCommentParts.CommentRelationshipType,
                    worksheet.ThreadedCommentParts, resolved, workbook);
            }
            ReadFilterControls(parts, workbookPartName!, relationships, resolved, workbook, recordBudget);

            ReadVbaProjectGraph(parts, workbookPartName!, relationships, resolved, workbook);
            ReadThemeGraph(parts, workbookPartName!, relationships, resolved, workbook);
            ReadCustomXmlGraphs(parts, workbookPartName!, relationships, resolved, workbook);
            ReadLinkedParts(parts, workbookPartName!, relationships, Write.XlsbThreadedCommentParts.PersonRelationshipType,
                workbook.PersonParts, resolved, workbook);
            ReadDocumentPropertyParts(parts, resolved, workbook);
            workbook.SharedStringCount = sharedStrings.Count;
            if (workbook.PreservedRecords.Count > 0) {
                workbook.AddDiagnostic(new XlsbImportDiagnostic(
                    "xlsb-records-preserved",
                    OfficeDiagnosticSeverity.Information,
                    $"Preserved {workbook.PreservedRecords.Count} BIFF12 records that are not yet projected into the normal workbook model."));
            }

            return workbook;
        }

        private static void ReadTables(XlsbPackagePartReader parts, XlsbSheet worksheet, int sheetIndex, XlsbImportOptions options,
            XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget, List<XlsbTablePartReader.PendingFormula> pending) {
            bool unreadable = false;
            foreach (XlsbPackageRelationship relationship in worksheet.Relationships.Values) {
                if (!XlsbTablePartReader.IsTableRelationship(relationship)) continue;
                string partName = XlsbPackagePartReader.ResolveTarget(worksheet.PartName!, relationship.Target);
                // Single-cell XML tables use their own part type and stay preserved natively.
                if (parts.GetContentType(partName) != Write.XlsbWorksheetTableWriter.ContentType) continue;
                XlsbTable table;
                try {
                    table = XlsbTablePartReader.Read(parts.ReadPart(partName, options.CancellationToken), relationship.Id, partName,
                        sheetIndex, options, recordBudget, pending);
                    if (workbook.Tables.ContainsKey(table.Id)) {
                        throw new InvalidDataException($"The XLSB workbook contains more than one table with id {table.Id}.");
                    }
                } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException or EndOfStreamException) {
                    // An unreadable table stays in its native part; the worksheet then keeps all of its tables unprojected.
                    workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-table-partial", OfficeDiagnosticSeverity.Warning,
                        $"Kept table part '{partName}' native because it could not be decoded: {exception.Message}", partName));
                    unreadable = true;
                    continue;
                }
                workbook.Tables.Add(table.Id, table);
                worksheet.Tables.Add(relationship.Id, table);
            }
            // The worksheet projects its tables only when every table part is readable (XlsbWorksheetTableReader). Decide it
            // here, before any name or cell formula is decoded, so formulas never name a table the model will not contain.
            if (unreadable) {
                foreach (XlsbTable table in worksheet.Tables.Values) table.IsProjected = false;
            }
        }

        private static void ParseWorkbookPart(
            byte[] bytes,
            string partName,
            XlsbImportOptions options,
            XlsbWorkbook workbook,
            XlsbRecordReadBudget recordBudget) {
            IReadOnlyList<XlsbRecord> records = ReadRecords(bytes, options, recordBudget);
            if (records.Count < 2 || records[0].Type != BrtBeginBook || records[records.Count - 1].Type != BrtEndBook) {
                throw new InvalidDataException($"The XLSB workbook part '{partName}' is missing its BrtBeginBook/BrtEndBook boundaries.");
            }

            foreach (XlsbRecord record in records) {
                options.CancellationToken.ThrowIfCancellationRequested();
                switch (record.Type) {
                    case BrtBeginBook:
                    case BrtEndBook:
                    case BrtBeginBundleShs:
                    case BrtEndBundleShs:
                    case BrtBeginExternals:
                    case BrtEndExternals:
                    case BrtBeginPivotCacheIDs:
                    case BrtEndPivotCacheIDs:
                    case BrtEndPivotCacheID:
                        break;
                    case BrtBeginPivotCacheID:
                        var pivotCache = new XlsbBinaryCursor(record.Data);
                        workbook.PivotCacheIds.Add((pivotCache.ReadUInt32(), pivotCache.ReadWideString(options, 255)));
                        break;
                    case BrtBookView:
                        // BrtBookView: five 32-bit window fields, then itabFirst and itabCur. Only the first view is read.
                        if (record.Data.Length >= 29 && !workbook.ActiveTab.HasValue) {
                            workbook.Window = new XlsbWorkbookWindow(record.Data);
                            workbook.FirstSheet = BitConverter.ToUInt32(record.Data, 20);
                            workbook.ActiveTab = BitConverter.ToUInt32(record.Data, 24);
                        }
                        break;
                    case BrtBundleSh:
                        var cursor = new XlsbBinaryCursor(record.Data);
                        uint state = cursor.ReadUInt32();
                        uint tabId = cursor.ReadUInt32();
                        string relationshipId = cursor.ReadWideString(options);
                        // Worksheet names have a format-level 31-character limit. Enforce
                        // it before allocating a name that formulas could repeat per cell.
                        string name = cursor.ReadWideString(options, 31);
                        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(relationshipId)) {
                            throw new InvalidDataException($"The BrtBundleSh record at offset {record.Offset} does not contain a worksheet name and relationship id.");
                        }

                        workbook.AddSheet(new XlsbSheet(name, relationshipId, tabId, state));
                        break;
                    case BrtWbProp:
                        if (record.Data.Length < 4) {
                            throw new InvalidDataException($"The BrtWbProp record at offset {record.Offset} is truncated.");
                        }

                        var propertiesCursor = new XlsbBinaryCursor(record.Data);
                        workbook.PropertyFlags = propertiesCursor.ReadUInt32();
                        workbook.Uses1904DateSystem = (workbook.PropertyFlags & 0x01U) != 0;
                        if (propertiesCursor.Remaining >= 4) {
                            workbook.DefaultThemeVersion = propertiesCursor.ReadUInt32();
                            if (propertiesCursor.Remaining > 0) workbook.CodeName = propertiesCursor.ReadWideString(options);
                        }
                        PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtCalcProp:
                        if (workbook.CalculationProperties != null) {
                            throw new InvalidDataException($"The XLSB workbook contains more than one BrtCalcProp record; duplicate found at offset {record.Offset}.");
                        }
                        workbook.CalculationProperties = ParseCalculationProperties(record);
                        break;
                    case XlsbCompatibilityVersionCodec.BrtWorkbookCompatibilityVersion:
                        workbook.CompatibilityVersion ??= XlsbCompatibilityVersionCodec.Read(record);
                        PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtBookProtection:
                    case BrtBookProtectionIso:
                        if (!TryReadWorkbookProtection(record, workbook)) PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtName:
                        workbook.AddDefinedName(ParseDefinedName(record, options));
                        break;
                    case BrtSupSelf:
                        if (record.Data.Length != 0) {
                            throw new InvalidDataException($"The BrtSupSelf record at offset {record.Offset} must have an empty payload.");
                        }
                        workbook.AddSupportingLink(true);
                        break;
                    case BrtSupBookSrc:
                        // The record names the External Link part, which is read next.
                        workbook.AddSupportingLink(false, new XlsbBinaryCursor(record.Data).ReadWideString(options, 255));
                        break;
                    case BrtSupSame:
                    case BrtSupAddin:
                        workbook.AddSupportingLink(false);
                        PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtExternSheet:
                        ParseExternalSheetReferences(record, workbook);
                        break;
                    case BrtWbProp14 when record.Data.SequenceEqual(DefaultWorkbookOptions):
                        break;
                    default:
                        if (XlsbFilterControlKind.FindWorkbookKind(record) is { } control) {
                            if (control.ReadReference(record) is { } reference) workbook.FilterControlIds.Add((control, reference));
                            break;
                        }
                        if (!XlsbWriteReservation.TryRead(record, workbook)) PreserveRecord(options, workbook, partName, record);
                        break;
                }
            }
            // Defined names are decoded once every table is known (see Load), so names such as Sales[Amount] resolve.
        }

        // Excel writes its picture and calculation options even when none was changed: images of 220 dpi that keep their editing data.
        private const int BrtWbProp14 = 1117;
        private static readonly byte[] DefaultWorkbookOptions = { 0, 0, 0, 0, 0, 0xDC, 0, 0, 0, 0, 0, 0, 0 };

        private static XlsbDefinedName ParseDefinedName(XlsbRecord record, XlsbImportOptions options) {
            var cursor = new XlsbBinaryCursor(record.Data);
            uint flags = cursor.ReadUInt32();
            if ((flags & 0xFFFC0000U) != 0) {
                throw new InvalidDataException($"The BrtName record at offset {record.Offset} contains reserved flags.");
            }

            byte shortcutKey = cursor.ReadByte();
            uint localSheetIndex = cursor.ReadUInt32();
            string name = cursor.ReadWideString(options, 255);
            if (string.IsNullOrWhiteSpace(name)) {
                throw new InvalidDataException($"The BrtName record at offset {record.Offset} has an empty name.");
            }

            uint tokenCount = cursor.ReadUInt32();
            // Excel stores some hidden names without a formula.
            if (tokenCount > 16_384 || tokenCount > cursor.Remaining) {
                throw new InvalidDataException($"The BrtName record at offset {record.Offset} has invalid formula-token length {tokenCount}.");
            }
            byte[] formulaTokens = cursor.ReadBytes(checked((int)tokenCount));
            uint extraCount = cursor.ReadUInt32();
            if (extraCount > cursor.Remaining) {
                throw new InvalidDataException($"The BrtName record at offset {record.Offset} has invalid formula-extra length {extraCount}.");
            }
            byte[] formulaExtraBytes = cursor.ReadBytes(checked((int)extraCount));
            string? comment = XlsbBinaryValueReader.ReadNullableWideString(cursor, 255, options);
            if ((flags & 0x00000008U) != 0) {
                XlsbBinaryValueReader.ReadNullableWideString(cursor, int.MaxValue, options);
                XlsbBinaryValueReader.ReadNullableWideString(cursor, int.MaxValue, options);
                XlsbBinaryValueReader.ReadNullableWideString(cursor, int.MaxValue, options);
                XlsbBinaryValueReader.ReadNullableWideString(cursor, int.MaxValue, options);
            }
            if (cursor.Remaining != 0) {
                throw new InvalidDataException($"The BrtName record at offset {record.Offset} has {cursor.Remaining} unexpected trailing payload bytes.");
            }

            return new XlsbDefinedName(
                flags,
                shortcutKey,
                localSheetIndex,
                name,
                formulaTokens,
                formulaExtraBytes,
                comment,
                record.Offset,
                record.Size);
        }

        private static void ParseExternalSheetReferences(XlsbRecord record, XlsbWorkbook workbook) {
            var cursor = new XlsbBinaryCursor(record.Data);
            uint count = cursor.ReadUInt32();
            if (count > 65_535 || count > cursor.Remaining / 12U) {
                throw new InvalidDataException($"The BrtExternSheet record at offset {record.Offset} has invalid reference count {count}.");
            }
            for (uint index = 0; index < count; index++) {
                workbook.AddExternalSheetReference(new XlsbExternalSheetReference(
                    cursor.ReadUInt32(),
                    cursor.ReadInt32(),
                    cursor.ReadInt32()));
            }
            if (cursor.Remaining != 0) {
                throw new InvalidDataException($"The BrtExternSheet record at offset {record.Offset} has {cursor.Remaining} unexpected trailing payload bytes.");
            }
        }

        private static void ResolveDefinedNames(XlsbImportOptions options, XlsbWorkbook workbook, string partName) {
            foreach (XlsbDefinedName definedName in workbook.DefinedNames) {
                if (definedName.LocalSheetIndex != uint.MaxValue
                    && definedName.LocalSheetIndex >= workbook.Sheets.Count) {
                    throw new InvalidDataException($"The XLSB defined name '{definedName.Name}' is scoped to missing sheet index {definedName.LocalSheetIndex}.");
                }

                if (XlsbDefinedNameFormulaCodec.TryDecode(
                    definedName,
                    workbook,
                    out string? formulaText,
                    out string? reason)) {
                    definedName.FormulaText = formulaText;
                    continue;
                }

                workbook.AddDiagnostic(new XlsbImportDiagnostic(
                    "xlsb-defined-name-preserved",
                    OfficeDiagnosticSeverity.Warning,
                    $"Preserved defined name '{definedName.Name}' without projecting {reason ?? "its formula"}.",
                    partName,
                    BrtName,
                    definedName.RecordOffset));
                if (options.ReportPreservedRecords) {
                    workbook.AddPreservedRecord(new XlsbPreservedRecordInfo(
                        partName,
                        BrtName,
                        definedName.RecordOffset,
                        definedName.PayloadLength));
                }
            }
        }

        private static XlsbCalculationProperties ParseCalculationProperties(XlsbRecord record) {
            if (record.Data.Length != 26) {
                throw new InvalidDataException($"The BrtCalcProp record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint calculationId = cursor.ReadUInt32();
            uint mode = cursor.ReadUInt32();
            uint iterationCount = cursor.ReadUInt32();
            double iterationDelta = cursor.ReadDouble();
            int concurrentThreadCount = cursor.ReadInt32();
            ushort flags = cursor.ReadUInt16();
            if (mode > 2U
                || double.IsNaN(iterationDelta)
                || double.IsInfinity(iterationDelta)
                || iterationDelta < 0D
                || (flags & 0xFE00) != 0
                || ((flags & 0x0080) != 0 && (concurrentThreadCount < 1 || concurrentThreadCount > 1024))) {
                throw new InvalidDataException($"The BrtCalcProp record at offset {record.Offset} contains invalid calculation settings.");
            }

            return new XlsbCalculationProperties(
                calculationId,
                mode,
                iterationCount,
                iterationDelta,
                concurrentThreadCount,
                flags);
        }

        /// <summary>
        /// Reads BrtBookProtection, or BrtBookProtectionIso (MS-XLSB 2.4.312), which holds salted password hashes and stands in front
        /// of the former. Returns false when the record has to stay native because the hashes can't be read.
        /// </summary>
        private static bool TryReadWorkbookProtection(XlsbRecord record, XlsbWorkbook workbook) {
            var cursor = new XlsbBinaryCursor(record.Data);
            if (record.Type == BrtBookProtectionIso) {
                try {
                    uint workbookSpins = cursor.ReadUInt32(), revisionsSpins = cursor.ReadUInt32();
                    ushort strongFlags = cursor.ReadUInt16();
                    XlsbPasswordHash first = XlsbPasswordHash.Read(cursor, workbookSpins, optional: true), second = XlsbPasswordHash.Read(cursor, revisionsSpins, optional: true);
                    if (cursor.Remaining == 0 && workbook.StrongProtection == null && workbook.WorkbookProtection == null && !(first.IsEmpty && second.IsEmpty)) {
                        workbook.StrongProtection = new XlsbWorkbookProtection(first, second, strongFlags);
                        return true;
                    }
                } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
                }
                workbook.StrongProtection = new XlsbWorkbookProtection(new XlsbPasswordHash(0), new XlsbPasswordHash(0), 0);
                return false;
            }
            if (workbook.WorkbookProtection != null) {
                throw new InvalidDataException($"The XLSB workbook contains more than one BrtBookProtection record; duplicate found at offset {record.Offset}.");
            }
            if (record.Data.Length != 6) {
                throw new InvalidDataException($"The BrtBookProtection record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }
            ushort workbookPassword = cursor.ReadUInt16();
            ushort revisionsPassword = cursor.ReadUInt16();
            ushort flags = cursor.ReadUInt16();
            if ((flags & 0xFFF8) != 0) {
                throw new InvalidDataException($"The BrtBookProtection record at offset {record.Offset} contains reserved protection flags.");
            }
            workbook.WorkbookProtection = workbook.StrongProtection is { IsEmpty: false } strong && workbookPassword == 0 && revisionsPassword == 0 && flags == strong.Flags
                ? strong : new XlsbWorkbookProtection(new XlsbPasswordHash(workbookPassword), new XlsbPasswordHash(revisionsPassword), flags);
            return true;
        }

        private static XlsbStylesheet? ReadStyles(
            XlsbPackagePartReader parts,
            string workbookPartName,
            IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
            XlsbImportOptions options,
            XlsbWorkbook workbook,
            XlsbRecordReadBudget recordBudget) {
            XlsbPackageRelationship? relationship = XlsbPackagePartReader.GetOptionalSingletonRelationship(
                relationships,
                StylesRelationshipSuffix,
                "styles");
            if (relationship == null) return null;

            string partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, relationship.Target);
            workbook.StylesheetPartName = partName;
            return XlsbStylesheetReader.Read(parts.ReadPart(partName, options.CancellationToken), partName, options, workbook,
                recordBudget);
        }

        private static IReadOnlyList<string> ReadSharedStrings(
            XlsbPackagePartReader parts,
            string workbookPartName,
            IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
            XlsbImportOptions options,
            XlsbWorkbook workbook,
            XlsbRecordReadBudget recordBudget) {
            XlsbPackageRelationship? relationship = XlsbPackagePartReader.GetOptionalSingletonRelationship(
                relationships,
                SharedStringsRelationshipSuffix,
                "shared-string");
            if (relationship == null) return Array.Empty<string>();

            string partName = XlsbPackagePartReader.ResolveTarget(workbookPartName, relationship.Target);
            IReadOnlyList<XlsbRecord> records = ReadRecords(parts.ReadPart(partName, options.CancellationToken), options,
                recordBudget);
            var values = new List<string>();
            long totalSharedStringCharacters = 0;
            bool hasBegin = false;
            bool hasEnd = false;
            foreach (XlsbRecord record in records) {
                options.CancellationToken.ThrowIfCancellationRequested();
                switch (record.Type) {
                    case BrtBeginSst:
                        hasBegin = true;
                        if (record.Size < 8) {
                            throw new InvalidDataException($"The BrtBeginSst record in '{partName}' is truncated.");
                        }
                        break;
                    case BrtSstItem:
                        if (values.Count >= options.MaxSharedStrings) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSharedStrings", options.MaxSharedStrings, message: $"The XLSB shared-string table exceeds the configured limit of {options.MaxSharedStrings} items.");
                        }

                        var cursor = new XlsbBinaryCursor(record.Data);
                        byte flags = cursor.ReadByte();
                        string value = cursor.ReadWideString(options.MaxSharedStringItemCharacters, "MaxSharedStringItemCharacters");
                        if (value.Length > options.MaxSharedStringCharacters - totalSharedStringCharacters) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSharedStringCharacters", options.MaxSharedStringCharacters,
                                message: $"The XLSB shared-string table exceeds the configured aggregate limit of {options.MaxSharedStringCharacters} characters.");
                        }
                        totalSharedStringCharacters += value.Length;
                        if (!XlsbTextRun.TryReadRuns(cursor, flags, value.Length, out XlsbTextRun[]? runs)) {
                            PreserveRecord(options, workbook, partName, record);
                        } else if (runs != null) {
                            workbook.SharedStringRuns[values.Count] = runs;
                        }
                        values.Add(value);
                        break;
                    case BrtEndSst:
                        hasEnd = true;
                        break;
                    default:
                        PreserveRecord(options, workbook, partName, record);
                        break;
                }
            }

            if (!hasBegin || !hasEnd) {
                throw new InvalidDataException($"The XLSB shared-string part '{partName}' is missing its boundary records.");
            }

            return values.AsReadOnly();
        }

        private static void ParseWorksheetPart(
            byte[] bytes,
            string partName,
            XlsbSheet worksheet,
            IReadOnlyDictionary<string, XlsbPackageRelationship> worksheetRelationships,
            IReadOnlyList<string> sharedStrings,
            XlsbImportOptions options,
            XlsbWorkbook workbook,
            XlsbRecordReadBudget recordBudget,
            ref int totalCells,
            ref int totalRowDefinitions,
            ref int totalMergedRanges,
            ref int totalHyperlinks) {
            int sheetIndex = workbook.Sheets.ToList().IndexOf(worksheet);
            IReadOnlyList<XlsbRecord> records = ReadRecords(bytes, options, recordBudget);
            if (records.Count < 2 || records[0].Type != BrtBeginSheet || records[records.Count - 1].Type != BrtEndSheet) {
                throw new InvalidDataException($"The XLSB worksheet part '{partName}' is missing its BrtBeginSheet/BrtEndSheet boundaries.");
            }

            XlsbRowInfo? currentRow = null;
            int previousRow = -1;
            int previousCellColumn = -1;
            int previousColumnEnd = -1;
            XlsbSheetView? primaryView = null;
            uint cellMetadata = 0, valueMetadata = 0;
            bool inSheetData = false;
            bool inColumnInfos = false;
            bool inMergeCells = false;
            bool sawSheetData = false;
            bool sawColumnInfos = false;
            bool sawMergeCells = false;
            XlsbAutoFilter? currentAutoFilter = null;
            XlsbAutoFilterColumn? currentFilterColumn = null;
            bool inFilterValues = false;
            bool inHeaderFooter = false;
            uint declaredMergeCount = 0;
            int actualMergeCount = 0;
            int futureDepth = 0;
            var features = new XlsbWorksheetFeatureReader(worksheet, workbook, sheetIndex, partName, options);
            int previousType = BrtBeginSheet;
            foreach (XlsbRecord record in records) {
                options.CancellationToken.ThrowIfCancellationRequested();
                if (Write.XlsbWorksheetPartWriter.NeedsSeparator(previousType, record.Type)) workbook.NeedsExtensionSeparators = true;
                previousType = record.Type;
                if (currentAutoFilter != null && !IsSupportedAutoFilterRecord(record.Type)) {
                    currentAutoFilter.HasUnsupportedContent = true;
                    if (currentFilterColumn != null) currentFilterColumn.HasUnsupportedContent = true;
                    PreserveRecord(options, workbook, partName, record);
                    continue;
                }
                bool future = !inSheetData && (futureDepth != 0 || record.Type == XlsbFutureRecord.BrtFRTBegin);
                if (future && record.Type == XlsbFutureRecord.BrtFRTBegin) futureDepth++;
                else if (future && record.Type == XlsbFutureRecord.BrtFRTEnd) futureDepth--;
                if (!inSheetData && features.TryRead(record)) continue;
                if (future) {
                    // A future record block may hold any record, such as a blank cell, which then isn't part of the cell table.
                    PreserveRecord(options, workbook, partName, record);
                    continue;
                }
                switch (record.Type) {
                    case BrtBeginSheet:
                    case BrtEndSheet:
                        break;
                    case BrtBeginSheetData:
                        if (inSheetData || sawSheetData) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains duplicate or nested BrtBeginSheetData records.");
                        }
                        inSheetData = true;
                        sawSheetData = true;
                        currentRow = null;
                        break;
                    case BrtEndSheetData:
                        if (!inSheetData) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains BrtEndSheetData without a matching begin record.");
                        }
                        inSheetData = false;
                        currentRow = null;
                        break;
                    case BrtWsDim:
                        if (worksheet.UsedRange != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtWsDim record.");
                        }
                        worksheet.UsedRange = ParseCellRange(record, "BrtWsDim");
                        break;
                    case BrtWsProp:
                        if (worksheet.Properties != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtWsProp record.");
                        }
                        worksheet.Properties = XlsbWorksheetPropertiesReader.Read(record, options);
                        break;
                    case BrtWsFmtInfo:
                        if (worksheet.FormatInfo != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtWsFmtInfo record.");
                        }
                        worksheet.FormatInfo = ParseWorksheetFormatInfo(record);
                        break;
                    case BrtBeginWsView:
                        if (!worksheet.ShowGridLines.HasValue) {
                            worksheet.ShowGridLines = XlsbWorksheetViewReader.ReadGridlines(record);
                        }
                        primaryView = worksheet.View == null ? XlsbWorksheetViewReader.ReadPrimaryView(record) : null;
                        if (primaryView != null) worksheet.View = primaryView;
                        // fSelected is bit 6 of the first flags byte; iWbkView follows 26 bytes of view settings.
                        if (!worksheet.TabSelected.HasValue && record.Data.Length >= 30 && BitConverter.ToUInt32(record.Data, 26) == 0U) {
                            worksheet.TabSelected = (record.Data[0] & 0x40) != 0;
                        }
                        break;
                    case BrtEndWsView:
                        primaryView = null;
                        break;
                    case BrtBeginWsViews:
                    case BrtEndWsViews:
                        break;
                    case BrtSel when primaryView != null && XlsbWorksheetViewReader.TryReadSelection(record, out XlsbSelection? selection):
                        primaryView.AddSelection(selection!);
                        break;
                    case BrtPane:
                        if (worksheet.Pane != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtPane record.");
                        }
                        worksheet.Pane = ParsePane(record);
                        break;
                    case BrtBeginColInfos:
                        if (inColumnInfos || sawColumnInfos) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains duplicate or nested BrtBeginColInfos records.");
                        }
                        inColumnInfos = true;
                        sawColumnInfos = true;
                        previousColumnEnd = -1;
                        break;
                    case BrtColInfo:
                        if (!inColumnInfos) {
                            throw new InvalidDataException($"The BrtColInfo record at offset {record.Offset} appears outside its collection.");
                        }
                        XlsbColumnInfo column = ParseColumnInfo(record, workbook);
                        if (column.FirstColumn - 1 <= previousColumnEnd) {
                            throw new InvalidDataException($"The BrtColInfo record at offset {record.Offset} overlaps or precedes another column definition.");
                        }
                        previousColumnEnd = column.LastColumn - 1;
                        worksheet.AddColumn(column);
                        break;
                    case BrtEndColInfos:
                        if (!inColumnInfos) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains BrtEndColInfos without a matching begin record.");
                        }
                        inColumnInfos = false;
                        break;
                    case BrtRowHdr:
                        if (!inSheetData) {
                            throw new InvalidDataException($"The XLSB row record at offset {record.Offset} appears outside BrtBeginSheetData/BrtEndSheetData.");
                        }
                        currentRow = ParseRowInfo(record, workbook, worksheet.FormatInfo?.DefaultRowHeight ?? 15D);
                        if (currentRow.Row - 1 <= previousRow) {
                            throw new InvalidDataException($"The XLSB row record at offset {record.Offset} is duplicated or out of order.");
                        }
                        previousRow = currentRow.Row - 1;
                        previousCellColumn = -1;
                        totalRowDefinitions = checked(totalRowDefinitions + 1);
                        if (totalRowDefinitions > options.MaxRowDefinitions) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRowDefinitions", options.MaxRowDefinitions,
                                message: $"The XLSB workbook exceeds the configured limit of {options.MaxRowDefinitions} row definitions.");
                        }
                        worksheet.AddRow(currentRow);
                        break;
                    case BrtBeginMergeCells:
                        if (inMergeCells || sawMergeCells) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains duplicate or nested BrtBeginMergeCells records.");
                        }
                        if (record.Data.Length != 4) {
                            throw new InvalidDataException($"The BrtBeginMergeCells record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
                        }
                        var mergeCountCursor = new XlsbBinaryCursor(record.Data);
                        declaredMergeCount = mergeCountCursor.ReadUInt32();
                        if (declaredMergeCount > options.MaxMergedRanges - totalMergedRanges) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMergedRanges", options.MaxMergedRanges, message: $"The XLSB worksheet '{worksheet.Name}' declares {declaredMergeCount} merged ranges, exceeding the configured limit of {options.MaxMergedRanges}.");
                        }
                        inMergeCells = true;
                        sawMergeCells = true;
                        actualMergeCount = 0;
                        break;
                    case BrtMergeCell:
                        if (!inMergeCells) {
                            throw new InvalidDataException($"The BrtMergeCell record at offset {record.Offset} appears outside its collection.");
                        }
                        actualMergeCount = checked(actualMergeCount + 1);
                        if (actualMergeCount > options.MaxMergedRanges) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMergedRanges", options.MaxMergedRanges, message: $"The XLSB workbook exceeds the configured limit of {options.MaxMergedRanges} merged ranges.");
                        }
                        worksheet.AddMergedRange(ParseCellRange(record, "BrtMergeCell"));
                        break;
                    case BrtEndMergeCells:
                        if (!inMergeCells || record.Data.Length != 0) {
                            throw new InvalidDataException($"The BrtEndMergeCells record at offset {record.Offset} is invalid or has no matching begin record.");
                        }
                        if (actualMergeCount != declaredMergeCount) {
                            throw new InvalidDataException($"The XLSB worksheet '{worksheet.Name}' declares {declaredMergeCount} merged ranges but contains {actualMergeCount} records.");
                        }
                        totalMergedRanges = checked(totalMergedRanges + actualMergeCount);
                        inMergeCells = false;
                        break;
                    case BrtHLink:
                        totalHyperlinks = checked(totalHyperlinks + 1);
                        if (totalHyperlinks > options.MaxHyperlinks) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxHyperlinks", options.MaxHyperlinks, message: $"The XLSB workbook exceeds the configured limit of {options.MaxHyperlinks} worksheet hyperlinks.");
                        }
                        worksheet.AddHyperlink(ParseHyperlink(record, worksheetRelationships, options));
                        break;
                    case BrtSheetProtection:
                    case BrtSheetProtectionIso:
                        if (!XlsbWorksheetProtectionReader.TryRead(record, worksheet, partName)) PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtBeginAFilter:
                        if (currentAutoFilter != null || worksheet.AutoFilter != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains duplicate or nested AutoFilter collections.");
                        }
                        currentAutoFilter = new XlsbAutoFilter(ParseCellRange(record, "BrtBeginAFilter"));
                        break;
                    case BrtBeginFilterColumn:
                        if (currentAutoFilter == null || currentFilterColumn != null || inFilterValues) {
                            throw new InvalidDataException($"The BrtBeginFilterColumn record at offset {record.Offset} appears outside its AutoFilter collection.");
                        }
                        currentFilterColumn = XlsbWorksheetAutoFilterReader.ReadColumn(record, currentAutoFilter);
                        currentAutoFilter.AddColumn(currentFilterColumn);
                        break;
                    case BrtBeginFilters:
                        if (currentFilterColumn == null || inFilterValues) {
                            throw new InvalidDataException($"The BrtBeginFilters record at offset {record.Offset} appears outside an AutoFilter column.");
                        }
                        XlsbWorksheetAutoFilterReader.ReadBeginFilters(record, currentFilterColumn);
                        inFilterValues = true;
                        break;
                    case BrtFilter:
                        if (currentFilterColumn == null || !inFilterValues) {
                            throw new InvalidDataException($"The BrtFilter record at offset {record.Offset} appears outside a filter-value collection.");
                        }
                        currentFilterColumn.AddValue(XlsbWorksheetAutoFilterReader.ReadValue(record));
                        break;
                    case BrtEndFilters:
                        if (record.Data.Length != 0 || currentFilterColumn == null || !inFilterValues) {
                            throw new InvalidDataException($"The BrtEndFilters record at offset {record.Offset} is invalid or has no matching begin record.");
                        }
                        inFilterValues = false;
                        break;
                    case XlsbAutoFilterCriteria.BrtAFilterDateGroupItem:
                        if (currentFilterColumn == null || !inFilterValues) {
                            throw new InvalidDataException($"The BrtAFilterDateGroupItem record at offset {record.Offset} appears outside a filter-value collection.");
                        }
                        XlsbWorksheetAutoFilterReader.ReadDateGroup(record, currentFilterColumn);
                        break;
                    case XlsbAutoFilterCriteria.BrtColorFilter:
                    case XlsbAutoFilterCriteria.BrtIconFilter:
                    case XlsbAutoFilterCriteria.BrtTop10Filter:
                    case XlsbAutoFilterCriteria.BrtDynamicFilter:
                    case XlsbAutoFilterCriteria.BrtBeginCustomFilters:
                    case XlsbAutoFilterCriteria.BrtEndCustomFilters:
                    case XlsbAutoFilterCriteria.BrtCustomFilter:
                        if (currentFilterColumn == null || inFilterValues) {
                            throw new InvalidDataException($"The AutoFilter criterion record {record.Type} at offset {record.Offset} appears outside an AutoFilter column.");
                        }
                        XlsbWorksheetAutoFilterReader.ReadCriterion(record, currentFilterColumn);
                        break;
                    case BrtEndFilterColumn:
                        if (record.Data.Length != 0 || currentFilterColumn == null || inFilterValues || currentFilterColumn.InCustomFilters) {
                            throw new InvalidDataException($"The BrtEndFilterColumn record at offset {record.Offset} is invalid or has no matching begin record.");
                        }
                        currentFilterColumn = null;
                        break;
                    case BrtEndAFilter:
                        if (record.Data.Length != 0 || currentAutoFilter == null || currentFilterColumn != null || inFilterValues) {
                            throw new InvalidDataException($"The BrtEndAFilter record at offset {record.Offset} is invalid or has no matching begin record.");
                        }
                        worksheet.AutoFilter = currentAutoFilter;
                        currentAutoFilter = null;
                        break;
                    case BrtPrintOptions:
                        if (worksheet.PrintOptions != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtPrintOptions record.");
                        }
                        worksheet.PrintOptions = XlsbWorksheetPrintSettingsReader.ReadPrintOptions(record);
                        break;
                    case BrtMargins:
                        if (worksheet.PageMargins != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtMargins record.");
                        }
                        worksheet.PageMargins = XlsbWorksheetPrintSettingsReader.ReadMargins(record);
                        break;
                    case BrtPageSetup:
                        if (worksheet.PageSetup != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains more than one BrtPageSetup record.");
                        }
                        worksheet.PageSetup = XlsbWorksheetPrintSettingsReader.ReadPageSetup(record);
                        XlsbWorksheetPrintSettingsReader.ValidatePrinterSettingsRelationship(record, worksheet.PageSetup, worksheetRelationships);
                        if (worksheet.PageSetup.UseFirstPageNumber && worksheet.PageSetup.FirstPageNumber < 0) {
                            workbook.AddDiagnostic(new XlsbImportDiagnostic(
                                "xlsb-pagesetup-first-page-preserved",
                                OfficeDiagnosticSeverity.Warning,
                                $"Preserved the negative first-page number {worksheet.PageSetup.FirstPageNumber} on worksheet '{worksheet.Name}', which has no equivalent in SpreadsheetML.",
                                partName,
                                record.Type,
                                record.Offset));
                        }
                        break;
                    case BrtBeginHeaderFooter:
                        if (inHeaderFooter || worksheet.HeaderFooter != null) {
                            throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains duplicate or nested header/footer collections.");
                        }
                        worksheet.HeaderFooter = XlsbWorksheetPrintSettingsReader.ReadHeaderFooter(record);
                        inHeaderFooter = true;
                        break;
                    case BrtEndHeaderFooter:
                        if (!inHeaderFooter || record.Data.Length != 0) {
                            throw new InvalidDataException($"The BrtEndHeaderFooter record at offset {record.Offset} is invalid or has no matching begin record.");
                        }
                        inHeaderFooter = false;
                        break;
                    case XlsbCellMetadata.BrtCellMeta when inSheetData:
                        // BrtCellMeta describes the cell record that follows it.
                        cellMetadata = XlsbCellMetadata.ReadBlock(record.Data);
                        if (!workbook.DynamicArrayBlocks.Contains(cellMetadata)) PreserveRecord(options, workbook, partName, record);
                        if (cellMetadata == 0U || cellMetadata > workbook.CellMetadataBlocks) workbook.CellMetadataBlocks = null;
                        break;
                    case XlsbCellMetadata.BrtValueMeta when inSheetData:
                        uint valueBlock = XlsbCellMetadata.ReadBlock(record.Data);
                        valueMetadata = workbook.FindRichValue(valueBlock);
                        // A block added later must not become the one this cell names.
                        if (valueBlock == 0U || valueBlock > (uint)workbook.ValueMetadataBlocks.Count) workbook.HasUnreadableRichValues = true;
                        if (valueMetadata == 0U) PreserveRecord(options, workbook, partName, record);
                        break;
                    case BrtCellBlank:
                    case BrtCellRk:
                    case BrtCellError:
                    case BrtCellBool:
                    case BrtCellReal:
                    case BrtCellSt:
                    case BrtCellIsst:
                    case BrtFmlaString:
                    case BrtFmlaNum:
                    case BrtFmlaBool:
                    case BrtFmlaError:
                    case BrtCellRString:
                        if (!inSheetData || currentRow == null) {
                            throw new InvalidDataException($"The XLSB cell record at offset {record.Offset} appears before a row header.");
                        }

                        totalCells = checked(totalCells + 1);
                        if (totalCells > options.MaxCells) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxCells", options.MaxCells, message: $"The XLSB workbook exceeds the configured limit of {options.MaxCells} populated cells.");
                        }

                        XlsbCell cell = XlsbWorksheetCellReader.Read(record, currentRow.Row - 1, sharedStrings, options, workbook, partName, sheetIndex);
                        if (!currentRow.ContainsZeroBasedColumn(cell.Column - 1)) {
                            throw new InvalidDataException($"The XLSB cell at row {cell.Row}, column {cell.Column} is not covered by its BrtRowHdr column spans.");
                        }
                        if (cell.Column - 1 <= previousCellColumn) {
                            throw new InvalidDataException(
                                $"The XLSB cell record at offset {record.Offset} is duplicated or out of order within its row.");
                        }
                        previousCellColumn = cell.Column - 1;
                        cell.IsDynamicArray = cellMetadata != 0U && workbook.DynamicArrayBlocks.Contains(cellMetadata);
                        if (cell.Kind == XlsbCellValueKind.Error || workbook.CarriedRichValues != null) cell.RichValueIndex = valueMetadata;
                        cellMetadata = valueMetadata = 0U;
                        worksheet.AddCell(cell);
                        break;
                    default:
                        PreserveRecord(options, workbook, partName, record);
                        break;
                }
            }

            if (inSheetData || futureDepth != 0 || inColumnInfos || inMergeCells || currentAutoFilter != null || currentFilterColumn != null || inFilterValues || inHeaderFooter) {
                throw new InvalidDataException($"The XLSB worksheet part '{partName}' contains an unterminated record collection.");
            }
            features.Complete();

            if (worksheet.AutoFilter?.HasUnsupportedContent == true) {
                workbook.AddDiagnostic(new XlsbImportDiagnostic(
                    "xlsb-autofilter-partial",
                    OfficeDiagnosticSeverity.Warning,
                    $"Projected the AutoFilter range on worksheet '{worksheet.Name}' while preserving criteria it cannot represent.",
                    partName));
            }

            worksheet.FormulaGroups = XlsbFormulaGroup.ReadGroups(records);
            var groupIndex = new XlsbFormulaGroup.OwnerIndex(worksheet.FormulaGroups);
            foreach (var member in worksheet.Cells.Where(cell => XlsbFormulaGroup.IsGroupReference(cell.FormulaPayloadBytes))) {
                var group = XlsbFormulaGroup.FindOwner(groupIndex, member.Row, member.Column, member.FormulaPayloadBytes);
                if (group != null) {
                    try {
                        byte[] materialized = group.Materialize(member.Row, member.Column);
                        int count = checked((int)XlsbFormulaGroup.Read(materialized, 2));
                        byte[] extra = materialized.Skip(10 + count).ToArray();
                        if (XlsbFormulaTextReader.TryRead(materialized.Skip(6).Take(count).ToArray(), out string? text, workbook, sheetIndex, extra)) member.FormulaText = text;
                    } catch (NotSupportedException) {
                        workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-formula-preserved", OfficeDiagnosticSeverity.Warning,
                            "Preserved an unsupported grouped formula and its cached result.", partName));
                    }
                }
            }
            // [MS-XLSB] makes BrtWsDim optional; without it the used range comes from the cells, as in Excel.
            if (!sawSheetData) {
                throw new InvalidDataException($"The XLSB worksheet part '{partName}' does not contain BrtBeginSheetData/BrtEndSheetData.");
            }
        }

        private static bool IsSupportedAutoFilterRecord(int recordType) =>
            recordType >= BrtBeginAFilter && recordType <= XlsbAutoFilterCriteria.BrtAFilterDateGroupItem;

        private static XlsbCellRange ParseCellRange(XlsbRecord record, string recordName) {
            if (record.Data.Length != 16) {
                throw new InvalidDataException($"The {recordName} record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint firstRow = cursor.ReadUInt32();
            uint lastRow = cursor.ReadUInt32();
            uint firstColumn = cursor.ReadUInt32();
            uint lastColumn = cursor.ReadUInt32();
            if (firstRow > lastRow || lastRow >= ExcelA1.MaxRows || firstColumn > lastColumn || lastColumn >= ExcelA1.MaxColumns) {
                throw new InvalidDataException($"The {recordName} record at offset {record.Offset} contains an invalid worksheet range.");
            }

            return new XlsbCellRange(
                checked((int)firstRow + 1),
                checked((int)lastRow + 1),
                checked((int)firstColumn + 1),
                checked((int)lastColumn + 1));
        }

        private static XlsbHyperlink ParseHyperlink(
            XlsbRecord record,
            IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
            XlsbImportOptions options) {
            if (record.Data.Length < 32) {
                throw new InvalidDataException($"The BrtHLink record at offset {record.Offset} is truncated.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            byte[] rangePayload = cursor.ReadBytes(16);
            var rangeRecord = new XlsbRecord(record.Offset, record.HeaderSize, BrtHLink, rangePayload);
            XlsbCellRange range = ParseCellRange(rangeRecord, "BrtHLink");
            string relationshipId = cursor.ReadWideString(options);
            string location = cursor.ReadWideString(options, MaximumHyperlinkLocationLengthExclusive - 1);
            string tooltip = cursor.ReadWideString(options, MaximumHyperlinkTooltipLengthExclusive - 1);
            string display = cursor.ReadWideString(options);
            if (cursor.Remaining != 0) {
                throw new InvalidDataException($"The BrtHLink record at offset {record.Offset} contains trailing payload bytes.");
            }

            string? externalTarget = null;
            if (!string.IsNullOrEmpty(relationshipId)) {
                if (!relationships.TryGetValue(relationshipId, out XlsbPackageRelationship? relationship)
                    || !relationship.IsExternal
                    || !relationship.Type.EndsWith(HyperlinkRelationshipSuffix, StringComparison.Ordinal)) {
                    throw new InvalidDataException($"The BrtHLink record at offset {record.Offset} refers to missing or invalid hyperlink relationship '{relationshipId}'.");
                }
                externalTarget = relationship.Target;
            } else if (string.IsNullOrWhiteSpace(location)) {
                throw new InvalidDataException($"The BrtHLink record at offset {record.Offset} has neither an external relationship nor an internal location.");
            }

            return new XlsbHyperlink(range, relationshipId, externalTarget, location, tooltip, display);
        }

        private static XlsbWorksheetFormatInfo ParseWorksheetFormatInfo(XlsbRecord record) {
            if (record.Data.Length != 12) {
                throw new InvalidDataException($"The BrtWsFmtInfo record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint encodedColumnWidth = cursor.ReadUInt32();
            ushort fallbackColumnWidth = cursor.ReadUInt16();
            ushort rowHeightTwips = cursor.ReadUInt16();
            uint flags = cursor.ReadUInt32();
            if ((flags & 0x0000FFF0U) != 0) {
                throw new InvalidDataException($"The BrtWsFmtInfo record at offset {record.Offset} sets reserved flags.");
            }

            byte maximumRowOutlineLevel = checked((byte)((flags >> 16) & 0xFFU));
            byte maximumColumnOutlineLevel = checked((byte)((flags >> 24) & 0xFFU));
            if (maximumRowOutlineLevel > 7 || maximumColumnOutlineLevel > 7) {
                throw new InvalidDataException($"The BrtWsFmtInfo record at offset {record.Offset} contains an invalid outline level.");
            }

            bool implicitColumnWidth = encodedColumnWidth == uint.MaxValue;
            if ((!implicitColumnWidth && encodedColumnWidth > ushort.MaxValue)
                || (implicitColumnWidth && fallbackColumnWidth > byte.MaxValue)) {
                throw new InvalidDataException($"The BrtWsFmtInfo record at offset {record.Offset} contains invalid default column width metadata.");
            }

            return new XlsbWorksheetFormatInfo(
                implicitColumnWidth ? (double?)null : encodedColumnWidth / 256D,
                implicitColumnWidth ? (uint?)fallbackColumnWidth : null,
                rowHeightTwips / 20D,
                (flags & 0x01U) != 0,
                (flags & 0x02U) != 0,
                maximumRowOutlineLevel,
                maximumColumnOutlineLevel,
                thickTop: (flags & 0x04U) != 0,
                thickBottom: (flags & 0x08U) != 0);
        }

        private static XlsbPaneInfo ParsePane(XlsbRecord record) {
            if (record.Data.Length != 29) {
                throw new InvalidDataException($"The BrtPane record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            double horizontalSplit = cursor.ReadDouble();
            double verticalSplit = cursor.ReadDouble();
            uint topRow = cursor.ReadUInt32();
            uint leftColumn = cursor.ReadUInt32();
            uint activePane = cursor.ReadUInt32();
            byte flags = cursor.ReadByte();
            if (double.IsNaN(horizontalSplit) || double.IsInfinity(horizontalSplit) || horizontalSplit < 0D
                || double.IsNaN(verticalSplit) || double.IsInfinity(verticalSplit) || verticalSplit < 0D
                || topRow >= ExcelA1.MaxRows || leftColumn >= ExcelA1.MaxColumns || activePane > 3U || (flags & 0xFC) != 0) {
                throw new InvalidDataException($"The BrtPane record at offset {record.Offset} contains invalid pane metadata.");
            }

            return new XlsbPaneInfo(
                horizontalSplit,
                verticalSplit,
                checked((int)topRow),
                checked((int)leftColumn),
                activePane,
                (flags & 0x01) != 0,
                (flags & 0x02) != 0);
        }

        private static XlsbColumnInfo ParseColumnInfo(XlsbRecord record, XlsbWorkbook workbook) {
            if (record.Data.Length != 18) {
                throw new InvalidDataException($"The BrtColInfo record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint firstColumn = cursor.ReadUInt32();
            uint lastColumn = cursor.ReadUInt32();
            uint encodedWidth = cursor.ReadUInt32();
            uint styleIndex = cursor.ReadUInt32();
            ushort flags = cursor.ReadUInt16();
            if (firstColumn > lastColumn || lastColumn >= ExcelA1.MaxColumns || encodedWidth > 255U * 256U || (flags & ~0x170F) != 0) {
                throw new InvalidDataException($"The BrtColInfo record at offset {record.Offset} contains invalid column metadata.");
            }
            ValidateStyleIndex(styleIndex, workbook, $"The BrtColInfo record at offset {record.Offset}");

            return new XlsbColumnInfo(
                checked((int)firstColumn + 1),
                checked((int)lastColumn + 1),
                encodedWidth / 256D,
                styleIndex,
                (flags & 0x0001) != 0,
                (flags & 0x0002) != 0,
                (flags & 0x0004) != 0,
                (flags & 0x0008) != 0,
                checked((byte)((flags >> 8) & 0x07)),
                (flags & 0x1000) != 0);
        }

        private static XlsbRowInfo ParseRowInfo(XlsbRecord record, XlsbWorkbook workbook, double defaultHeight) {
            if (record.Data.Length < 17) {
                throw new InvalidDataException($"The BrtRowHdr record at offset {record.Offset} is truncated.");
            }

            var cursor = new XlsbBinaryCursor(record.Data);
            uint zeroBasedRow = cursor.ReadUInt32();
            uint styleIndex = cursor.ReadUInt32();
            ushort heightTwips = cursor.ReadUInt16();
            byte extraFlags = cursor.ReadByte();
            byte flags = cursor.ReadByte();
            byte phoneticFlags = cursor.ReadByte();
            uint spanCount = cursor.ReadUInt32();
            if (zeroBasedRow >= ExcelA1.MaxRows || (extraFlags & 0xFC) != 0 || (flags & 0x80) != 0 || (phoneticFlags & 0xFE) != 0 || spanCount > 16) {
                throw new InvalidDataException($"The BrtRowHdr record at offset {record.Offset} contains invalid row metadata.");
            }
            if (cursor.Remaining != checked((int)spanCount * 8)) {
                throw new InvalidDataException($"The BrtRowHdr record at offset {record.Offset} has an invalid column-span payload.");
            }
            ValidateStyleIndex(styleIndex, workbook, $"The BrtRowHdr record at offset {record.Offset}");

            var row = new XlsbRowInfo(
                checked((int)zeroBasedRow + 1),
                styleIndex,
                heightTwips,
                checked((byte)(flags & 0x07)),
                (flags & 0x08) != 0,
                (flags & 0x10) != 0,
                (flags & 0x20) != 0,
                (flags & 0x40) != 0,
                (phoneticFlags & 0x01) != 0,
                thickTop: (extraFlags & 0x01) != 0,
                thickBottom: (extraFlags & 0x02) != 0,
                storesHeight: (flags & 0x20) != 0 || heightTwips != 0 && heightTwips != Math.Round(defaultHeight * 20D));
            int previousLast = -1;
            for (uint index = 0; index < spanCount; index++) {
                uint firstColumn = cursor.ReadUInt32();
                uint lastColumn = cursor.ReadUInt32();
                if (firstColumn > lastColumn
                    || lastColumn >= ExcelA1.MaxColumns
                    || firstColumn / 1024U != lastColumn / 1024U
                    || firstColumn <= previousLast) {
                    throw new InvalidDataException($"The BrtRowHdr record at offset {record.Offset} contains an invalid column span.");
                }
                previousLast = checked((int)lastColumn);
                row.AddSpan(checked((int)firstColumn), checked((int)lastColumn));
            }
            return row;
        }

        private static void ValidateStyleIndex(uint styleIndex, XlsbWorkbook workbook, string context) {
            int availableFormats = workbook.Stylesheet?.CellFormats.Count ?? 1;
            if (styleIndex >= availableFormats) {
                throw new InvalidDataException($"{context} refers to missing cell format {styleIndex}; the styles part exposes {availableFormats} format(s).");
            }
        }

        private static IReadOnlyList<XlsbRecord> ReadRecords(byte[] bytes, XlsbImportOptions options,
            XlsbRecordReadBudget budget) {
            using var stream = new MemoryStream(bytes, writable: false);
            return XlsbRecordReader.ReadAll(stream, options.MaxRecordBytes, budget, options.CancellationToken);
        }

        private static void PreserveRecord(
            XlsbImportOptions options,
            XlsbWorkbook workbook,
            string partName,
            XlsbRecord record) {
            if (!options.ReportPreservedRecords) return;
            workbook.AddPreservedRecord(new XlsbPreservedRecordInfo(partName, record.Type, record.Offset, record.Size));
        }
    }
}
