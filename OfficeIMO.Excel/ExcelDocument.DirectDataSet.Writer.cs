using System.Globalization;
using System.Data;
using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
            private const int XmlWriterBufferSize = 65536;
            private const int StackallocTextEntryByteLimit = 4096;
            private const string DateStyleAttribute = " s=\"1\"";
            private const string TimeStyleAttribute = " s=\"2\"";
            private const string CellValueDateStyleAttribute = " s=\"3\"";
            private const string CellValueTimeStyleAttribute = " s=\"4\"";
            private const int CachedRawIntegerCellLimit = 65536;
            private const int CachedSharedStringCellLimit = 1024;
            private const int CachedCellReferencePrefixColumnLimit = 64;
            private static readonly UTF8Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
            private static readonly DateTime ExcelMinimumSupportedDateTimeOffset = DateTime.FromOADate(2);
#if NET7_0_OR_GREATER
            private static readonly DateTime NineteenHundredFastDateSerialMinimum = new DateTime(1900, 3, 1);
            private static readonly DateTime NineteenFourFastDateSerialMinimum = new DateTime(1904, 1, 1);
            private static readonly string[] FiveDigitDayMinuteFractionSuffixes = CreateFiveDigitDayMinuteFractionSuffixes();
            private static readonly ulong[] DecimalPowers = [
                1UL,
                10UL,
                100UL,
                1_000UL,
                10_000UL,
                100_000UL,
                1_000_000UL,
                10_000_000UL,
                100_000_000UL,
                1_000_000_000UL,
                10_000_000_000UL,
                100_000_000_000UL,
                1_000_000_000_000UL,
                10_000_000_000_000UL,
                100_000_000_000_000UL,
                1_000_000_000_000_000UL,
                10_000_000_000_000_000UL,
                100_000_000_000_000_000UL
            ];
#endif
            private static readonly string?[] RawNonNegativeIntegerCellCache = new string?[CachedRawIntegerCellLimit];
            private static readonly string?[] SharedStringCellCache = new string?[CachedSharedStringCellLimit];
            private static readonly string[][] CellReferencePrefixCache = CreateCellReferencePrefixCache();

            internal static void Write(Stream stream, DirectDataSetWorkbookModel model, CancellationToken ct, string? themeXml, bool disableSharedStrings = false, bool collectSharedStrings = false, OfficeTheme? theme = null, bool allowBackgroundCompression = false) {
                DirectStylePlan stylePlan = DirectStylePlan.Create(model);
                DirectColumnWritePlan[] columnWritePlans = CreateColumnWritePlans(model, stylePlan, ct);
                var sharedStrings = disableSharedStrings ? null
                    : collectSharedStrings ? DirectSharedStringTable.CreateStreaming()
                    : DirectSharedStringTable.Create(model, columnWritePlans, ct);
                using ExcelPackageArchive archive = ExcelPackageArchive.Create(stream);
                WritePackagePreamble(archive, model, stylePlan, sharedStrings != null, themeXml, theme);
                if (sharedStrings != null && !collectSharedStrings) {
                    WriteSharedStrings(archive, sharedStrings, ct);
                }

                bool canCancel = ct.CanBeCanceled;
                for (int i = 0; i < model.Sheets.Count; i++) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    var sheet = model.Sheets[i];
                    WriteWorksheet(archive, sheet, model.DateTimeOffsetWriteStrategy, model.DateSystem, sharedStrings, stylePlan, columnWritePlans[i], ct, allowBackgroundCompression: allowBackgroundCompression);
                    if (sheet.HasTable) {
                        string sheetIndexText = InvariantNumberText.Get(sheet.Index);
                        WriteTextEntry(archive, "xl/worksheets/_rels/sheet" + sheetIndexText + ".xml.rels",
                            "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table" + sheetIndexText + ".xml\"/>" +
                            "</Relationships>");
                        WriteTable(archive, sheet);
                    }
                }
                if (sharedStrings != null && collectSharedStrings) {
                    WriteSharedStrings(archive, sharedStrings, ct);
                }
            }

            private static void WritePackagePreamble(
                ExcelPackageArchive archive,
                DirectDataSetWorkbookModel model,
                DirectStylePlan stylePlan,
                bool includeSharedStrings, string? themeXml = null, OfficeTheme? theme = null,
                (string? Core, string? Application) properties = default) {
                WriteContentTypes(archive, model.Sheets, includeSharedStrings, themeXml != null);
                WriteTextEntry(archive, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" +
                    "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>" +
                    "</Relationships>");
                WriteCoreProperties(archive, properties.Core);
                WriteAppProperties(archive, properties.Application);
                WriteWorkbook(archive, model);
                WriteWorkbookRelationships(archive, model.Sheets.Count, includeSharedStrings, themeXml != null);
                WriteStyles(archive, stylePlan, theme);
                if (themeXml != null) WriteTextEntry(archive, "xl/theme/theme1.xml", themeXml);
            }

            internal static bool TryCreateExtendedWritePlan(DirectDataSetWorkbookModel model, CancellationToken ct, out ExtendedDirectWritePlan? plan, bool disableSharedStrings = false) {
                DirectStylePlan stylePlan = DirectStylePlan.Create(model);
                DirectColumnWritePlan[] columnWritePlans = CreateColumnWritePlans(model, stylePlan, ct);
                var sharedStrings = disableSharedStrings ? null : DirectSharedStringTable.Create(model, columnWritePlans, ct);

                plan = new ExtendedDirectWritePlan(model, stylePlan, columnWritePlans, sharedStrings);
                return true;
            }

            internal static void WriteExtendedStyles(ExcelPackageArchive archive, string stylesXml) {
                WriteTextEntry(archive, "xl/styles.xml", "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + stylesXml);
            }

            /// <summary>
            /// Builds the direct stylesheet with the workbook's differential formats and custom number formats added,
            /// since conditional formats and pivots refer to them by id. Direct number formats whose id the workbook
            /// uses for another code move to a free id; only the direct cell formats refer to them. Returns null when
            /// both stylesheets define differential formats.
            /// </summary>
            internal static string? CreateExtendedStylesXml(DirectStylePlan stylePlan, OfficeXmlNode workbookStyles, OfficeTheme? theme) {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                string stylesXml = CreateStylesXml(stylePlan, theme);
                OfficeXmlNode differentialFormats = workbookStyles.Child(ns, "dxfs");
                bool hasDifferentialFormats = differentialFormats.FirstChild.Exists;
                var workbookFormats = new Dictionary<uint, string>();
                foreach (OfficeXmlNode format in workbookStyles.Child(ns, "numFmts").Children(ns, "numFmt")) {
                    if (format.UInt32Attribute("numFmtId") is uint id) workbookFormats[id] = format.Attribute("formatCode") ?? string.Empty;
                }
                if (!hasDifferentialFormats && workbookFormats.Count == 0) return stylesXml;

                byte[] bytes = Encoding.UTF8.GetBytes(stylesXml);
                OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
                var stylesheet = new OfficeXmlNode(tree, tree.Root);
                OfficeXmlNode directDifferentials = stylesheet.Child(ns, "dxfs");
                if (hasDifferentialFormats && directDifferentials.FirstChild.Exists) return null;

                OfficeXmlNode existingFormats = stylesheet.Child(ns, "numFmts");
                List<OfficeXmlNode> directFormats = existingFormats.Children(ns, "numFmt").ToList();
                uint highestId = Math.Max(workbookFormats.Keys.DefaultIfEmpty(163U).Max(),
                    directFormats.Select(format => format.UInt32Attribute("numFmtId") ?? 0U).DefaultIfEmpty(163U).Max());
                uint nextId = highestId == uint.MaxValue ? 164U : Math.Max(164U, highestId + 1U);
                var reservedIds = new HashSet<uint>(workbookFormats.Keys);
                foreach (OfficeXmlNode format in directFormats)
                    if (format.UInt32Attribute("numFmtId") is uint reserved) reservedIds.Add(reserved);
                var moved = new Dictionary<uint, uint>();
                var merged = new SortedDictionary<uint, string>(workbookFormats);
                foreach (OfficeXmlNode format in directFormats) {
                    uint id = format.UInt32Attribute("numFmtId") ?? 0U;
                    string code = format.Attribute("formatCode") ?? string.Empty;
                    if (!workbookFormats.TryGetValue(id, out string? workbookCode)) {
                        merged[id] = code;
                    } else if (!string.Equals(workbookCode, code, StringComparison.Ordinal)) {
                        uint target = workbookFormats.FirstOrDefault(pair => string.Equals(pair.Value, code, StringComparison.Ordinal)).Key;
                        if (target == 0U) {
                            while (!reservedIds.Add(nextId)) nextId = nextId == uint.MaxValue ? 164U : nextId + 1U;
                            target = nextId;
                            nextId = nextId == uint.MaxValue ? 164U : nextId + 1U;
                            merged[target] = code;
                        }
                        moved[id] = target;
                    }
                }

                OfficeXmlNode numberingFormats = stylesheet.CreateElement(ns, "numFmts");
                numberingFormats.SetInt32Attribute("count", merged.Count);
                foreach (KeyValuePair<uint, string> pair in merged) {
                    OfficeXmlNode format = numberingFormats.CreateElement(ns, "numFmt");
                    format.SetUInt32Attribute("numFmtId", pair.Key);
                    format.SetAttribute("formatCode", pair.Value);
                    numberingFormats.Append(format);
                }
                stylesheet.InsertBefore(numberingFormats, existingFormats.Exists ? existingFormats : stylesheet.FirstChild);
                if (existingFormats.Exists) existingFormats.Remove();

                if (moved.Count != 0) {
                    foreach (OfficeXmlNode section in stylesheet.Children()) {
                        if (section.NamespaceId != ns || section.LocalName is not ("cellXfs" or "cellStyleXfs")) continue;
                        foreach (OfficeXmlNode cellFormat in section.Children(ns, "xf")) {
                            if (cellFormat.UInt32Attribute("numFmtId") is uint id && moved.TryGetValue(id, out uint target))
                                cellFormat.SetUInt32Attribute("numFmtId", target);
                        }
                    }
                }
                if (hasDifferentialFormats) {
                    OfficeXmlNode anchor = directDifferentials.Exists ? directDifferentials : stylesheet.Child(ns, "tableStyles");
                    stylesheet.InsertBefore(differentialFormats.Clone(), anchor);
                    if (directDifferentials.Exists) directDifferentials.Remove();
                }

                return Encoding.UTF8.GetString(stylesheet.OuterXml());
            }

            internal static void WriteExtendedSharedStrings(ExcelPackageArchive archive, ExtendedDirectWritePlan plan) {
                if (plan.SharedStrings != null) {
                    WriteSharedStrings(archive, plan.SharedStrings);
                }
            }

            internal static void WriteExtendedWorksheet(ExcelPackageArchive archive, ExtendedDirectWritePlan plan, DirectDataSetSheetModel sheet, string worksheetPath, string? tableRelationshipId, CancellationToken ct, bool allowBackgroundCompression = false) {
                int sheetIndex = GetExtendedSheetIndex(plan, sheet);
                WriteWorksheet(archive, sheet, plan.Model.DateTimeOffsetWriteStrategy, plan.Model.DateSystem, plan.SharedStrings, plan.StylePlan, plan.ColumnWritePlans[sheetIndex], ct, worksheetPath, tableRelationshipId, allowBackgroundCompression);
            }

            /// <summary>
            /// Writes the worksheet XML that <see cref="WriteExtendedWorksheet"/> puts in its entry. The plan's shared
            /// strings and styles are only read, so sheets of one plan can be written concurrently.
            /// </summary>
            internal static void WriteExtendedWorksheetContents(Stream output, ExtendedDirectWritePlan plan, DirectDataSetSheetModel sheet, string? tableRelationshipId, CancellationToken ct) {
                int sheetIndex = GetExtendedSheetIndex(plan, sheet);
                using var writer = new PooledUtf8TextWriter(output, Utf8NoBom, XmlWriterBufferSize, leaveOpen: true);
                WriteWorksheetContents(writer, sheet, plan.Model.DateTimeOffsetWriteStrategy, plan.Model.DateSystem,
                    plan.SharedStrings, plan.StylePlan, plan.ColumnWritePlans[sheetIndex], ct, tableRelationshipId);
            }

            private static int GetExtendedSheetIndex(ExtendedDirectWritePlan plan, DirectDataSetSheetModel sheet) {
                for (int i = 0; i < plan.Model.Sheets.Count && i < plan.ColumnWritePlans.Length; i++) {
                    if (ReferenceEquals(plan.Model.Sheets[i], sheet)) {
                        return i;
                    }
                }

                throw new InvalidOperationException("The direct worksheet is not part of the extended direct write plan.");
            }

            private static void WriteContentTypes(ExcelPackageArchive archive, IReadOnlyList<DirectDataSetSheetModel> sheets, bool includeSharedStrings, bool includeTheme = false) {
                var builder = new StringBuilder(1024 + sheets.Count * 260);
                builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                builder.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
                builder.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
                builder.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
                builder.Append("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
                builder.Append("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
                builder.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
                builder.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
                if (includeSharedStrings) {
                    builder.Append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
                }

                if (includeTheme) builder.Append("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");

                foreach (var sheet in sheets) {
                    string sheetIndexText = InvariantNumberText.Get(sheet.Index);
                    builder.Append("<Override PartName=\"/xl/worksheets/sheet");
                    builder.Append(sheetIndexText);
                    builder.Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    if (sheet.HasTable) {
                        builder.Append("<Override PartName=\"/xl/tables/table");
                        builder.Append(sheetIndexText);
                        builder.Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>");
                    }
                }

                builder.Append("</Types>");
                WriteTextEntry(archive, "[Content_Types].xml", builder.ToString());
            }

            private static void WriteWorkbook(ExcelPackageArchive archive, DirectDataSetWorkbookModel model) {
                IReadOnlyList<DirectDataSetSheetModel> sheets = model.Sheets;
                var builder = new StringBuilder(256 + sheets.Count * 120);
                builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                builder.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                if (model.DateSystem == ExcelDateSystem.NineteenFour) {
                    builder.Append("<workbookPr date1904=\"1\"/>");
                }

                builder.Append("<bookViews><workbookView/></bookViews><sheets>");
                foreach (var sheet in sheets) {
                    builder.Append("<sheet name=\"");
                    AppendEscaped(builder, sheet.SheetName);
                    string sheetIndexText = InvariantNumberText.Get(sheet.Index);
                    builder.Append("\" sheetId=\"");
                    builder.Append(sheetIndexText);
                    builder.Append("\" r:id=\"rId");
                    builder.Append(sheetIndexText);
                    builder.Append("\"/>");
                }

                builder.Append("</sheets></workbook>");
                WriteTextEntry(archive, "xl/workbook.xml", builder.ToString());
            }

            private static void WriteWorkbookRelationships(ExcelPackageArchive archive, int sheetCount, bool includeSharedStrings, bool includeTheme = false) {
                var builder = new StringBuilder(384 + sheetCount * 160);
                builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                builder.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                for (int i = 1; i <= sheetCount; i++) {
                    string indexText = InvariantNumberText.Get(i);
                    builder.Append("<Relationship Id=\"rId");
                    builder.Append(indexText);
                    builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet");
                    builder.Append(indexText);
                    builder.Append(".xml\"/>");
                }

                builder.Append("<Relationship Id=\"rId");
                builder.Append(InvariantNumberText.Get(sheetCount + 1));
                builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
                if (includeSharedStrings) {
                    builder.Append("<Relationship Id=\"rId");
                    builder.Append(InvariantNumberText.Get(sheetCount + 2));
                    builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>");
                }

                if (includeTheme) {
                    builder.Append("<Relationship Id=\"rId");
                    builder.Append(InvariantNumberText.Get(sheetCount + (includeSharedStrings ? 3 : 2)));
                    builder.Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>");
                }
                builder.Append("</Relationships>");
                WriteTextEntry(archive, "xl/_rels/workbook.xml.rels", builder.ToString());
            }

            private static void WriteCoreProperties(ExcelPackageArchive archive, string? xml) {
                WriteTextEntry(archive, "docProps/core.xml", xml ??
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
                    "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
                    "xmlns:dcterms=\"http://purl.org/dc/terms/\" " +
                    "xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" " +
                    "xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"/>");
            }

            private static void WriteAppProperties(ExcelPackageArchive archive, string? xml) {
                WriteTextEntry(archive, "docProps/app.xml", xml ??
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" " +
                    "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
                    "<Application>OfficeIMO.Excel</Application>" +
                    "</Properties>");
            }

            private static void WriteStyles(ExcelPackageArchive archive, DirectStylePlan stylePlan, OfficeTheme? theme = null) =>
                WriteTextEntry(archive, "xl/styles.xml", "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + CreateStylesXml(stylePlan, theme));

            private static string CreateStylesXml(DirectStylePlan stylePlan, OfficeTheme? theme = null) {
                if (stylePlan.TabularStyles != null) {
                    return stylePlan.TabularStyles.Stylesheet.OuterXml;
                }
                var builder = new StringBuilder(1024 + stylePlan.CustomNumberFormats.Count * 160);
                builder.Append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
                builder.Append("<numFmts count=\"");
                builder.Append((2 + stylePlan.CustomNumberFormats.Count).ToString(CultureInfo.InvariantCulture));
                builder.Append("\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd hh:mm\"/><numFmt numFmtId=\"165\" formatCode=\"[h]:mm:ss\"/>");
                for (int i = 0; i < stylePlan.CustomNumberFormats.Count; i++) {
                    builder.Append("<numFmt numFmtId=\"");
                    builder.Append((166 + i).ToString(CultureInfo.InvariantCulture));
                    builder.Append("\" formatCode=\"");
                    AppendEscaped(builder, stylePlan.CustomNumberFormats[i]);
                    builder.Append("\"/>");
                }

                builder.Append("</numFmts>");
                builder.Append("<fonts count=\"1\"><font><sz val=\"");
                builder.Append(((theme ?? OfficeTheme.Default).TypeScale.Body.ToPoints()).ToString(CultureInfo.InvariantCulture));
                builder.Append("\"/><color theme=\"1\"/><name val=\"");
                AppendEscaped(builder, (theme ?? OfficeTheme.Default).Fonts.Body.Family);
                // Keep Normal literal, as editable workbooks do, when the workbook theme is replaced.
                builder.Append("\"/><family val=\"2\"/></font></fonts>");
                builder.Append("<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>");
                builder.Append("<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>");
                builder.Append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
                builder.Append("<cellXfs count=\"");
                builder.Append((5 + stylePlan.CustomNumberFormats.Count).ToString(CultureInfo.InvariantCulture));
                builder.Append("\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"46\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>");
                for (int i = 0; i < stylePlan.CustomNumberFormats.Count; i++) {
                    builder.Append("<xf numFmtId=\"");
                    builder.Append((166 + i).ToString(CultureInfo.InvariantCulture));
                    builder.Append("\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>");
                }

                builder.Append("</cellXfs>");
                builder.Append("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
                builder.Append("<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/>");
                builder.Append("</styleSheet>");
                return builder.ToString();
            }

            private static void WriteSharedStrings(ExcelPackageArchive archive, DirectSharedStringTable sharedStrings, CancellationToken ct = default) {
                ct.ThrowIfCancellationRequested();
                using var stream = archive.OpenEntry("xl/sharedStrings.xml", CompressionLevel.Fastest);
                using var writer = new PooledUtf8TextWriter(stream, Utf8NoBom, XmlWriterBufferSize, leaveOpen: true);

                writer.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                writer.Write("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"");
                WriteInvariant(writer, sharedStrings.TotalStringReferences);
                writer.Write("\" uniqueCount=\"");
                WriteInvariant(writer, sharedStrings.Values.Count);
                writer.Write("\">");
                IReadOnlyList<string> values = sharedStrings.Values;
                for (int i = 0; i < values.Count; i++) {
                    if ((i & 1023) == 0) ct.ThrowIfCancellationRequested();
                    string value = values[i];
                    writer.Write("<si><t");
                    if (NeedsPreserveSpace(value)) {
                        writer.Write(" xml:space=\"preserve\"");
                    }

                    writer.Write(">");
                    WriteSanitizedEscaped(writer, value);
                    writer.Write("</t></si>");
                }

                writer.Write("</sst>");
            }

        }

    }
}
