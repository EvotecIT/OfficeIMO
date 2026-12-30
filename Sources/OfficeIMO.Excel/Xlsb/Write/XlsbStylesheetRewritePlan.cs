using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Rewrites the style table of a loaded workbook. Entries that did not change keep their source records, together with the
    /// records behind them that are not read; only changed and new entries are encoded.
    /// </summary>
    internal sealed partial class XlsbStylesheetRewritePlan {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtBeginFmts = 615;
        private const int BrtEndFmts = 616;
        private const int BrtBeginStyles = 619;
        private const int BrtEndStyles = 620;
        private const int BrtBeginFonts = 611;
        private const int BrtEndFonts = 612;
        private const int BrtBeginCellXfs = 617;
        private const int BrtEndCellXfs = 618;
        private const int BrtBeginDxfs = 505;
        private const int BrtEndDxfs = 506;
        private const int MaximumFonts = 0xFFD3;
        private const int MaximumCellFormats = 0xFF96;

        private XlsbStylesheetRewritePlan(string? partName, byte[]? replacement, int cellFormatCount) {
            PartName = partName;
            Replacement = replacement;
            CellFormatCount = cellFormatCount;
        }

        /// <summary>Keeps the source style table unchanged, for a save that leaves the new formatting out.</summary>
        internal static XlsbStylesheetRewritePlan KeepSource(XlsbWorkbook sourceWorkbook) =>
            new XlsbStylesheetRewritePlan(sourceWorkbook.StylesheetPartName, replacement: null,
                sourceWorkbook.Stylesheet?.CellFormats.Count ?? 1);

        internal string? PartName { get; }

        internal byte[]? Replacement { get; }

        internal int CellFormatCount { get; }

        /// <param name="document">The workbook being saved.</param>
        /// <param name="sourceWorkbook">The workbook as it was loaded.</param>
        /// <param name="sourcePartBytes">The source style table.</param>
        /// <param name="maximumBytes">The most bytes the new style table may take.</param>
        /// <param name="textFonts">Fonts of formatted text, added after the workbook's own.</param>
        /// <param name="keepSource">Adds only <paramref name="textFonts"/>, for a save that leaves the new formatting out.</param>
        internal static XlsbStylesheetRewritePlan Create(
            ExcelDocument document,
            XlsbWorkbook sourceWorkbook,
            byte[]? sourcePartBytes, long maximumBytes = int.MaxValue, IReadOnlyList<OfficeXmlNode>? textFonts = null, bool keepSource = false) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sourceWorkbook);

            OfficeXmlNode current = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document));
            if (sourceWorkbook.Stylesheet == null) {
                if (current.Exists) {
                    throw new NotSupportedException("Native XLSB rewriting cannot add a workbook style table to a source that did not contain one. Save style changes as .xlsx.");
                }
                return new XlsbStylesheetRewritePlan(partName: null, replacement: null, cellFormatCount: 1);
            }
            if (string.IsNullOrWhiteSpace(sourceWorkbook.StylesheetPartName) || sourcePartBytes == null) {
                throw new InvalidDataException("The loaded XLSB style table has no source package part.");
            }
            if (current.IsNone) {
                throw new NotSupportedException("Native XLSB rewriting cannot remove the workbook style table. Save style changes as .xlsx.");
            }

            OfficeXmlNode expected = XlsbStylesheetProjector.Create(sourceWorkbook.Stylesheet).Root;
            if (keepSource) current = expected;
            if (textFonts is not { Count: > 0 } && XlsbProjectionXmlComparer.SameContent(current, expected)) {
                return new XlsbStylesheetRewritePlan(
                    sourceWorkbook.StylesheetPartName,
                    replacement: null,
                    sourceWorkbook.Stylesheet.CellFormats.Count);
            }

            XlsbStylesheet source = sourceWorkbook.Stylesheet;
            ValidateCollections(current, expected);
            OfficeXmlNode[] fonts = Items(current, "fonts", "font").Concat(textFonts ?? Array.Empty<OfficeXmlNode>()).ToArray();
            OfficeXmlNode[] styleFormats = Items(current, "cellStyleXfs", "xf");
            OfficeXmlNode[] cellFormats = Items(current, "cellXfs", "xf");
            OfficeXmlNode[] differentialFormats = Items(current, "dxfs", "dxf");
            int fillCount = Items(current, "fills", "fill").Length, borderCount = Items(current, "borders", "border").Length;
            if (fonts.Length > MaximumFonts || cellFormats.Length > MaximumCellFormats || styleFormats.Length > MaximumCellFormats
                || fillCount > ushort.MaxValue || borderCount > ushort.MaxValue)
                throw new NotSupportedException("The XLSB formatting collection exceeds its native index limit.");
            ValidateCellFormats(styleFormats, fonts.Length, fillCount, borderCount, styleFormatCount: null);
            ValidateCellFormats(cellFormats, fonts.Length, fillCount, borderCount, styleFormats.Length);
            ValidateNumberFormats(current, source, styleFormats.Concat(cellFormats));

            Entry[] fontEntries = Entries("fonts", fonts, Items(expected, "fonts", "font"), font => {
                ValidateFont(font);
                return XlsbStylesheetPartWriter.CreateFontRecord(font);
            });
            RefuseChangedTextFonts(sourceWorkbook, fontEntries);
            var collections = new List<Collection> {
                new Collection(BrtBeginFonts, BrtEndFonts, source.Fonts.Count, fontEntries),
                new Collection(603, 604, source.Fills.Count, Entries("fills", Items(current, "fills", "fill"), Items(expected, "fills", "fill"), XlsbStylesheetPartWriter.CreateFillRecord)),
                new Collection(613, 614, source.Borders.Count, Entries("borders", Items(current, "borders", "border"), Items(expected, "borders", "border"), XlsbStylesheetPartWriter.CreateBorderRecord)),
                new Collection(626, 627, source.CellStyleFormats.Count, Entries("style formats", styleFormats, Items(expected, "cellStyleXfs", "xf"),
                    format => XlsbStylesheetPartWriter.CreateCellFormatRecord(format, isStyleFormat: true))),
                new Collection(BrtBeginCellXfs, BrtEndCellXfs, source.CellFormats.Count, Entries("cell formats", cellFormats, Items(expected, "cellXfs", "xf"),
                    format => XlsbStylesheetPartWriter.CreateCellFormatRecord(format, parent: XlsbStylesheetPartWriter.ParentFormat(format, styleFormats)))),
                new Collection(BrtBeginDxfs, BrtEndDxfs, source.DifferentialFormats.Count, Entries("differential formats", differentialFormats, Items(expected, "dxfs", "dxf"),
                    Styles.XlsbDifferentialFormatCodec.CreateRecord, source.PartialDifferentialFormats))
            };
            if (Changed(current, expected, "numFmts")) collections.Add(new Collection(BrtBeginFmts, BrtEndFmts, source.NumberFormats.Count, Items(current, "numFmts", "numFmt")
                .Select(format => {
                    ushort id = checked((ushort)XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId")!.Value);
                    bool kept = source.NumberFormats.TryGetValue(id, out string? code) && code == format.Attribute("formatCode");
                    return new Entry(kept ? id : -1, kept ? null : XlsbStylesheetPartWriter.CreateNumberFormatRecord(format));
                }).ToArray()));
            if (Changed(current, expected, "cellStyles")) {
                OfficeXmlNode[] styles = Items(current, "cellStyles", "cellStyle"), sourceStyles = source.CellStyles.Count == 0
                    ? Array.Empty<OfficeXmlNode>() : Items(expected, "cellStyles", "cellStyle");
                IReadOnlyList<XlsbGeneratedRecord> records = XlsbStylesheetPartWriter.CreateCellStyleRecords(styles, styleFormats.Length);
                int next = 0;
                collections.Add(new Collection(BrtBeginStyles, BrtEndStyles, source.CellStyles.Count, styles.Select((style, index) => {
                    for (int item = next; item < sourceStyles.Length; item++) {
                        if (style.Attribute("name") != sourceStyles[item].Attribute("name")) continue;
                        next = item + 1;
                        return XlsbProjectionXmlComparer.SameContent(style, sourceStyles[item]) ? new Entry(item, null) : new Entry(item, records[index]);
                    }
                    return new Entry(-1, records[index]);
                }).ToArray()));
            }
            var blocks = new List<Block>();
            if (Changed(current, expected, "tableStyles")) blocks.Add(new Block(Styles.XlsbStyleExtrasCodec.BrtBeginTableStyles, Styles.XlsbStyleExtrasCodec.BrtEndTableStyles,
                source.TableStyles.Exists, output => Styles.XlsbStyleExtrasCodec.WriteTableStyles(output, current.Child(Spreadsheet, "tableStyles"), differentialFormats.Length)));
            if (Changed(current, expected, "colors")) blocks.Add(new Block(Styles.XlsbStyleExtrasCodec.BrtBeginColorPalette, Styles.XlsbStyleExtrasCodec.BrtEndColorPalette,
                source.Colors.Exists, output => Styles.XlsbStyleExtrasCodec.WriteColors(output, current.Child(Spreadsheet, "colors"))));
            byte[] replacement = RewriteCollections(sourcePartBytes, collections, blocks, maximumBytes);
            return new XlsbStylesheetRewritePlan(sourceWorkbook.StylesheetPartName, replacement, cellFormats.Length);
        }

        private static OfficeXmlNode[] Items(OfficeXmlNode stylesheet, string collection, string child) =>
            stylesheet.Child(Spreadsheet, collection).Children(Spreadsheet, child).ToList().ToArray();

        private static bool Changed(OfficeXmlNode current, OfficeXmlNode expected, string collection) {
            OfficeXmlNode actual = current.Child(Spreadsheet, collection), baseline = expected.Child(Spreadsheet, collection);
            return actual.Exists != baseline.Exists || actual.Exists && !XlsbProjectionXmlComparer.SameContent(actual, baseline);
        }

        private static void ValidateCollections(OfficeXmlNode current, OfficeXmlNode expected) {
            if (!AttributesMatch(current, expected, ignoreCount: false)) ThrowUnsupportedMutation();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode collection in current.Children()) {
                OfficeXmlNode baseline = expected.Child(Spreadsheet, collection.LocalName);
                string? item = collection.NamespaceId != Spreadsheet ? null : collection.LocalName switch {
                    "numFmts" => "numFmt", "fonts" => "font", "fills" => "fill", "borders" => "border", "cellStyleXfs" or "cellXfs" => "xf",
                    "cellStyles" => "cellStyle", "dxfs" => "dxf", _ => null
                };
                if (item != null) {
                    if (collection.Children().Count != collection.Children(Spreadsheet, item).Count)
                        throw new NotSupportedException($"Native XLSB rewriting found unsupported content in the style collection '{collection.LocalName}'.");
                    if (baseline.Exists ? !AttributesMatch(collection, baseline, ignoreCount: true)
                        : collection.Attributes().Any(attribute => attribute.LocalName != "count")) ThrowUnsupportedMutation();
                } else if (collection.NamespaceId != Spreadsheet || collection.LocalName is not ("tableStyles" or "colors")
                    && (baseline.IsNone || !XlsbProjectionXmlComparer.SameContent(collection, baseline))) ThrowUnsupportedMutation();
                if (!seen.Add(collection.LocalName)) ThrowUnsupportedMutation();
            }
        }

        /// <summary>Pairs entries that other records refer to by position with the source entry at the same position.</summary>
        private static Entry[] Entries(string name, OfficeXmlNode[] current, OfficeXmlNode[] expected,
            Func<OfficeXmlNode, XlsbGeneratedRecord> encode, ICollection<int>? partial = null) {
            if (current.Length < expected.Length)
                throw new NotSupportedException($"Native XLSB rewriting cannot remove existing {name}, because other records refer to them by position. Save as .xlsx.");
            var entries = new Entry[current.Length];
            for (int index = 0; index < current.Length; index++) {
                bool existing = index < expected.Length;
                if (existing && XlsbProjectionXmlComparer.SameContent(current[index], expected[index])) {
                    entries[index] = new Entry(index, null);
                    continue;
                }
                if (existing && partial?.Contains(index) == true)
                    throw new NotSupportedException($"Native XLSB rewriting cannot change one of the existing {name}, because the file holds more of it than could be read. Save as .xlsx.");
                entries[index] = new Entry(existing ? index : -1, encode(current[index]));
            }
            return entries;
        }

        /// <summary>Formatted text and notes refer to fonts by position, and their own look must not follow a changed font.</summary>
        private static void RefuseChangedTextFonts(XlsbWorkbook source, Entry[] fonts) {
            var changed = new HashSet<int>(fonts.Where(static entry => entry.Source >= 0 && entry.Record != null).Select(static entry => entry.Source));
            if (changed.Count == 0) return;
            IEnumerable<XlsbTextRun[]?> texts = source.SharedStringRuns.Values
                .Concat(source.Sheets.SelectMany(static sheet => sheet.Cells).Select(static cell => cell.TextRuns))
                .Concat(source.Sheets.SelectMany(static sheet => sheet.Comments?.Items ?? Array.Empty<XlsbComment>()).Select(static comment => comment.Runs));
            if (texts.Any(runs => runs != null && runs.Any(run => changed.Contains(run.Font))))
                throw new NotSupportedException("Native XLSB rewriting cannot change a font that formatted text in the workbook uses. Save as .xlsx.");
        }

        private static void ValidateNumberFormats(OfficeXmlNode current, XlsbStylesheet source, IEnumerable<OfficeXmlNode> cellFormats) {
            var ids = new HashSet<uint>();
            foreach (OfficeXmlNode format in Items(current, "numFmts", "numFmt")) {
                uint id = XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") ?? 0U;
                if (id > ushort.MaxValue || id < 164 && !source.NumberFormats.ContainsKey((ushort)id) || !ids.Add(id))
                    throw new NotSupportedException("XLSB number format ids must be unique and at most 65535; new formats require ids of at least 164.");
            }
            if (cellFormats.Any(format => XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") is uint id && id >= 164 && !ids.Contains(id)))
                throw new NotSupportedException("An XLSB cell format refers to an undefined custom number format.");
        }

        private static bool AttributesMatch(OfficeXmlNode current, OfficeXmlNode expected, bool ignoreCount) {
            static IEnumerable<OfficeXmlAttribute> SortedAttributes(OfficeXmlNode node, bool ignoreCount) => node.Attributes()
                .Where(attribute => !ignoreCount || attribute.LocalName != "count")
                .OrderBy(attribute => attribute.NamespaceUri, StringComparer.Ordinal)
                .ThenBy(attribute => attribute.LocalName, StringComparer.Ordinal);
            return SortedAttributes(current, ignoreCount).SequenceEqual(SortedAttributes(expected, ignoreCount));
        }

        private static void ValidateFont(OfficeXmlNode font) {
            var properties = new HashSet<string>(StringComparer.Ordinal);
            if (font.HasAttributes || ExcelBinaryMarkup.HasUnsupportedFormattingContent(font, static name => name == "font"))
                ThrowUnsupportedFont();
            foreach (OfficeXmlNode child in font.Children()) {
                if (child.NamespaceId != Spreadsheet || !properties.Add(child.LocalName)) ThrowUnsupportedFont();
                string[] attributes = child.LocalName switch {
                    "color" => new[] { "auto", "indexed", "rgb", "theme", "tint" },
                    "b" or "i" or "strike" or "outline" or "shadow" or "condense" or "extend" or "vertAlign"
                        or "u" or "family" or "charset" or "scheme" or "sz" or "name" => new[] { "val" },
                    _ => Array.Empty<string>()
                };
                if (attributes.Length == 0 || XlsbWorkbookMarkup.UnsupportedAttribute(child, attributes) != null) ThrowUnsupportedFont();
            }

            static void ThrowUnsupportedFont() =>
                throw new NotSupportedException("Native XLSB rewriting cannot encode opaque content in a font. Save style changes as .xlsx.");
        }

        private static void ValidateCellFormats(
            IEnumerable<OfficeXmlNode> formats,
            int fontCount,
            int fillCount,
            int borderCount,
            int? styleFormatCount) {
            foreach (OfficeXmlNode format in formats) {
                uint fontId = XlsbWorkbookMarkup.ReadUInt32(format, "fontId") ?? 0U;
                uint fillId = XlsbWorkbookMarkup.ReadUInt32(format, "fillId") ?? 0U;
                uint borderId = XlsbWorkbookMarkup.ReadUInt32(format, "borderId") ?? 0U;
                uint parentId = XlsbWorkbookMarkup.ReadUInt32(format, "xfId") ?? 0U;
                if (fontId >= fontCount || fillId >= fillCount || borderId >= borderCount || parentId >= styleFormatCount) {
                    throw new NotSupportedException("Native XLSB rewriting found a cell format with an out-of-range style reference.");
                }
            }
        }

        private static void ThrowUnsupportedMutation() =>
            throw new NotSupportedException("Native XLSB rewriting cannot write extensions or other unknown content in the workbook style table. Save as .xlsx.");
    }
}
