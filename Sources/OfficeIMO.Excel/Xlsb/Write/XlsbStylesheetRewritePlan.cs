using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Builds a preservation-aware append-only rewrite for loaded XLSB style tables.</summary>
    internal sealed class XlsbStylesheetRewritePlan {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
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

            ValidateRootAndUnchangedCollections(current, expected);
            OfficeXmlNode[] fonts = GetAppendedItems(current, expected, "fonts", "font", "fonts");
            OfficeXmlNode[] fills = GetAppendedItems(current, expected, "fills", "fill", "fills");
            OfficeXmlNode[] borders = GetAppendedItems(current, expected, "borders", "border", "borders");
            OfficeXmlNode[] formats = GetAppendedItems(current, expected, "numFmts", "numFmt", "number formats");
            OfficeXmlNode[] xfs = GetAppendedItems(current, expected, "cellXfs", "xf", "cell formats");
            OfficeXmlNode[] dxfs = GetAppendedItems(current, expected, "dxfs", "dxf", "differential formats");
            if (textFonts != null) fonts = fonts.Concat(textFonts).ToArray();
            foreach (OfficeXmlNode font in fonts) ValidateAddedFont(font);
            int fontCount = checked(sourceWorkbook.Stylesheet.Fonts.Count + fonts.Length);
            int fillCount = checked(sourceWorkbook.Stylesheet.Fills.Count + fills.Length);
            int borderCount = checked(sourceWorkbook.Stylesheet.Borders.Count + borders.Length);
            int cellFormatCount = checked(sourceWorkbook.Stylesheet.CellFormats.Count + xfs.Length);
            if (fontCount > MaximumFonts || cellFormatCount > MaximumCellFormats || fillCount > ushort.MaxValue || borderCount > ushort.MaxValue)
                throw new NotSupportedException("The XLSB formatting collection exceeds its native index limit.");
            ValidateAddedCellFormats(xfs, fontCount, fillCount, borderCount, sourceWorkbook.Stylesheet.CellStyleFormats.Count);
            var ids = new HashSet<uint>();
            var appended = new HashSet<OfficeXmlNode>(formats);
            foreach (var format in current.Child(Spreadsheet, "numFmts").Children(Spreadsheet, "numFmt")) {
                uint id = XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") ?? 0U;
                if (id > ushort.MaxValue || (appended.Contains(format) && id < 164) || !ids.Add(id)) throw new NotSupportedException("XLSB number format ids must be unique and at most 65535; appended formats require ids of at least 164.");
            }
            if (xfs.Any(format => XlsbWorkbookMarkup.ReadUInt32(format, "numFmtId") is uint id && id >= 164 && !ids.Contains(id)))
                throw new NotSupportedException("An appended XLSB cell format refers to an undefined custom number format.");
            var collections = new[] {
                new Collection(615, 616, sourceWorkbook.Stylesheet.NumberFormats.Count, formats.Select(XlsbStylesheetPartWriter.CreateNumberFormatRecord).ToArray()),
                new Collection(BrtBeginFonts, BrtEndFonts, sourceWorkbook.Stylesheet.Fonts.Count, fonts.Select(XlsbStylesheetPartWriter.CreateFontRecord).ToArray()),
                new Collection(603, 604, sourceWorkbook.Stylesheet.Fills.Count, fills.Select(XlsbStylesheetPartWriter.CreateFillRecord).ToArray()),
                new Collection(613, 614, sourceWorkbook.Stylesheet.Borders.Count, borders.Select(XlsbStylesheetPartWriter.CreateBorderRecord).ToArray()),
                new Collection(BrtBeginCellXfs, BrtEndCellXfs, sourceWorkbook.Stylesheet.CellFormats.Count, xfs.Select(format => XlsbStylesheetPartWriter.CreateCellFormatRecord(format)).ToArray()),
                new Collection(BrtBeginDxfs, BrtEndDxfs, sourceWorkbook.Stylesheet.DifferentialFormats.Count, dxfs.Select(Styles.XlsbDifferentialFormatCodec.CreateRecord).ToArray())
            };
            byte[] replacement = RewriteCollections(sourcePartBytes, collections, maximumBytes);
            return new XlsbStylesheetRewritePlan(sourceWorkbook.StylesheetPartName, replacement, cellFormatCount);
        }

        private static void ValidateRootAndUnchangedCollections(OfficeXmlNode current, OfficeXmlNode expected) {
            if (!AttributesMatch(current, expected, ignoreCount: false)) ThrowUnsupportedMutation();
            static bool Editable(OfficeXmlNode node) => node.NamespaceId == Spreadsheet
                && node.LocalName is "fonts" or "fills" or "borders" or "numFmts" or "cellXfs" or "dxfs";
            if (current.Children().ToList().Where(Editable).GroupBy(element => element.LocalName).Any(group => group.Count() != 1)) ThrowUnsupportedMutation();
            OfficeXmlNode[] currentChildren = current.Children().ToList().Where(element => !Editable(element)).ToArray();
            OfficeXmlNode[] expectedChildren = expected.Children().ToList().Where(element => !Editable(element)).ToArray();
            if (currentChildren.Length != expectedChildren.Length) ThrowUnsupportedMutation();
            for (int index = 0; index < currentChildren.Length; index++)
                if (!XlsbProjectionXmlComparer.SameContent(currentChildren[index], expectedChildren[index])) ThrowUnsupportedMutation();
            foreach (OfficeXmlNode actual in current.Children().ToList().Where(Editable)) {
                OfficeXmlNode baseline = expected.Child(Spreadsheet, actual.LocalName);
                if (baseline.Exists && !AttributesMatch(actual, baseline, ignoreCount: true)) ThrowUnsupportedMutation();
                if (baseline.IsNone && actual.Attributes().Any(attribute => attribute.LocalName != "count")) ThrowUnsupportedMutation();
            }
        }

        private static OfficeXmlNode[] GetAppendedItems(OfficeXmlNode current, OfficeXmlNode expected,
            string collection, string child, string collectionName) {
            current = current.Child(Spreadsheet, collection);
            expected = expected.Child(Spreadsheet, collection);
            OfficeXmlNode[] actualItems = current.Children(Spreadsheet, child).ToList().ToArray();
            OfficeXmlNode[] expectedItems = expected.Children(Spreadsheet, child).ToList().ToArray();
            if (current.Children().Count != actualItems.Length || expected.Children().Count != expectedItems.Length) {
                throw new NotSupportedException($"Native XLSB rewriting found unsupported child content in the {collectionName} collection.");
            }
            if (actualItems.Length < expectedItems.Length) ThrowUnsupportedMutation();
            for (int index = 0; index < expectedItems.Length; index++) {
                if (!XlsbProjectionXmlComparer.SameContent(actualItems[index], expectedItems[index])) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot modify or reorder existing {collectionName}. Save style changes as .xlsx.");
                }
            }
            return actualItems.Skip(expectedItems.Length).ToArray();
        }

        private static bool AttributesMatch(OfficeXmlNode current, OfficeXmlNode expected, bool ignoreCount) {
            static IEnumerable<OfficeXmlAttribute> SortedAttributes(OfficeXmlNode node, bool ignoreCount) => node.Attributes()
                .Where(attribute => !ignoreCount || attribute.LocalName != "count")
                .OrderBy(attribute => attribute.NamespaceUri, StringComparer.Ordinal)
                .ThenBy(attribute => attribute.LocalName, StringComparer.Ordinal);
            return SortedAttributes(current, ignoreCount).SequenceEqual(SortedAttributes(expected, ignoreCount));
        }

        private static void ValidateAddedFont(OfficeXmlNode font) {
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
                throw new NotSupportedException("Native XLSB rewriting cannot encode opaque content in an appended font. Save style changes as .xlsx.");
        }

        private static void ValidateAddedCellFormats(
            IEnumerable<OfficeXmlNode> formats,
            int fontCount,
            int fillCount,
            int borderCount,
            int styleFormatCount) {
            foreach (OfficeXmlNode format in formats) {
                uint fontId = XlsbWorkbookMarkup.ReadUInt32(format, "fontId") ?? 0U;
                uint fillId = XlsbWorkbookMarkup.ReadUInt32(format, "fillId") ?? 0U;
                uint borderId = XlsbWorkbookMarkup.ReadUInt32(format, "borderId") ?? 0U;
                uint parentId = XlsbWorkbookMarkup.ReadUInt32(format, "xfId") ?? 0U;
                if (fontId >= fontCount || fillId >= fillCount || borderId >= borderCount || parentId >= styleFormatCount) {
                    throw new NotSupportedException("Native XLSB rewriting found an appended cell format with an out-of-range style reference.");
                }
            }
        }

        private sealed record Collection(int Begin, int End, int OriginalCount, IReadOnlyList<XlsbGeneratedRecord> Added);

        /// <summary>Adds differential formats behind the ones of a Styles part.</summary>
        internal static byte[] AppendDifferentialFormats(byte[] stylesheet, int existing, IReadOnlyList<XlsbGeneratedRecord> added, long maximumBytes) =>
            RewriteCollections(stylesheet, new[] { new Collection(BrtBeginDxfs, BrtEndDxfs, existing, added) }, maximumBytes);

        private static byte[] RewriteCollections(byte[] sourcePartBytes, IReadOnlyList<Collection> collections, long maximumBytes) {
            using var input = new MemoryStream(sourcePartBytes, writable: false);
            var records = XlsbRecordReader.ReadAll(input);
            var missing = new HashSet<int>();
            foreach (var collection in collections) {
                var begins = records.Select((record, index) => (record, index)).Where(item => item.record.Type == collection.Begin).ToArray();
                var ends = records.Select((record, index) => (record, index)).Where(item => item.record.Type == collection.End).ToArray();
                if (begins.Length == 0 && ends.Length == 0 && collection.OriginalCount == 0) { missing.Add(collection.Begin); continue; }
                if (begins.Length != 1 || ends.Length != 1 || begins[0].index >= ends[0].index)
                    throw new InvalidDataException("The XLSB formatting collection has invalid framing.");
                ValidateDeclaredCount(begins[0].record, collection.OriginalCount, "formatting");
            }
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            // Fmts is optional and precedes fonts. Other core collections are mandatory in a projected source.
            foreach (var record in records) {
                if (record.Type == BrtBeginFonts && missing.Contains(615)) {
                    var formats = collections[0];
                    if (formats.Added.Count > 0) {
                        WriteCountRecord(output, formats.Begin, formats.Added.Count);
                        WriteGeneratedRecords(output, formats.Added);
                        XlsbRecordWriter.Write(output, formats.End, Array.Empty<byte>());
                    }
                }
                var begin = collections.FirstOrDefault(collection => collection.Begin == record.Type);
                var end = collections.FirstOrDefault(collection => collection.End == record.Type);
                if (begin != null) WriteCountRecord(output, record.Type, checked(begin.OriginalCount + begin.Added.Count));
                else {
                    if (end != null) WriteGeneratedRecords(output, end.Added);
                    XlsbRecordWriter.Write(output, record.Type, record.Data);
                }
            }
            if (collections.Any(collection => collection.Begin != 615 && missing.Contains(collection.Begin) && collection.Added.Count > 0))
                throw new InvalidDataException("The source XLSB stylesheet is missing a required formatting collection.");
            return output.ToArray();
        }

        private static void ValidateDeclaredCount(XlsbRecord record, int expected, string description) {
            if (record.Data.Length != 4) {
                throw new InvalidDataException($"The XLSB {description} collection has an invalid count payload.");
            }
            uint declared = (uint)(record.Data[0]
                | (record.Data[1] << 8)
                | (record.Data[2] << 16)
                | (record.Data[3] << 24));
            if (declared != expected) {
                throw new InvalidDataException($"The XLSB {description} collection declares {declared} items but the loaded model contains {expected}.");
            }
        }

        private static void WriteCountRecord(Stream output, int type, int count) {
            byte[] payload = {
                (byte)count,
                (byte)(count >> 8),
                (byte)(count >> 16),
                (byte)(count >> 24)
            };
            XlsbRecordWriter.Write(output, type, payload);
        }

        private static void WriteGeneratedRecords(Stream output, IEnumerable<XlsbGeneratedRecord> records) {
            foreach (XlsbGeneratedRecord record in records) {
                XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
        }

        private static void ThrowUnsupportedMutation() =>
            throw new NotSupportedException("Native XLSB rewriting supports append-only font, fill, border, number-format, cell-format and differential-format additions to the workbook style table. Save other style changes as .xlsx.");
    }
}
