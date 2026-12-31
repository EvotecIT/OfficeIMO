using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;
using static OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordTree;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Maps the slicers of a worksheet and the cache behind them to the records of a Slicers and a Slicer Cache part (MS-XLSB
    /// 2.1.7.48 and 2.1.7.47) and back. Only caches of pivot tables with worksheet data and of tables have a counterpart.
    /// </summary>
    internal static class XlsbSlicerCodec {
        private const string Excel2010 = XlsbFilterControlKind.Excel2010, Excel2013 = XlsbFilterControlKind.Excel2013;
        private const string HideItemsUri = "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}";
        private const int BrtBeginSlicerCache = 1075, BrtEndSlicerCache = 1076, BrtBeginSlicerCacheDef = 1077, BrtEndSlicerCacheDef = 1078,
            BrtBeginSlicer = 1083, BrtEndSlicer = 1084, BrtSlicerCachePivotTables = 1085, BrtBeginSlicerCacheNative = 1100, BrtEndSlicerCacheNative = 1101,
            BrtSlicerCacheNativeItem = 1102, BrtBeginSlicers = 1115, BrtEndSlicers = 1116, BrtBeginTableSlicerCache = 2077, BrtEndTableSlicerCache = 2078,
            BrtSlicerCacheHideItemsWithNoData = 2105;
        private const uint MaximumColumns = 20_000;

        #region Slicers

        internal static byte[] WriteSlicers(IEnumerable<OfficeXmlNode> slicers, long maximumBytes) {
            var tree = new XlsbRecordTree();
            tree.Write(BrtBeginSlicers, Array.Empty<byte>());
            foreach (OfficeXmlNode slicer in slicers) {
                if (!slicer.Is(Excel2010, "slicer")) throw Unsupported(slicer, slicer.Parent);
                foreach (OfficeXmlNode child in slicer.Children()) if (!IsEmptyExtensionList(child)) throw Unsupported(child, slicer);
                var fields = new XlsbRecordFields(slicer);
                SlicerFields(fields);
                if (slicer.UInt32Attribute("columnCount") is 0 or > MaximumColumns) throw fields.Unsupported("columnCount");
                tree.Write(BrtBeginSlicer, fields.Complete());
                tree.Write(BrtEndSlicer, Array.Empty<byte>());
            }
            tree.Write(BrtEndSlicers, Array.Empty<byte>());
            return tree.ToArray(maximumBytes);
        }

        internal static OfficeXmlNode ReadSlicers(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options, out int skipped) {
            var tree = new XlsbRecordTree(records, options);
            OfficeXmlNode slicers = CreateRoot("slicers");
            Expect(tree, BrtBeginSlicers);
            while (tree.NextType == BrtBeginSlicer) {
                OfficeXmlNode slicer = slicers.Append(slicers.CreateElement(Excel2010, "slicer", string.Empty));
                var fields = new XlsbRecordFields(slicer, tree.Take().Data, options);
                SlicerFields(fields);
                fields.Complete();
                tree.Extensions(slicer, XlsbWriteLoss.Codes.Slicer, null);
                Expect(tree, BrtEndSlicer);
            }
            Expect(tree, BrtEndSlicers);
            ExpectEnd(tree);
            skipped = tree.SkippedExtensions;
            return slicers;
        }

        private static void SlicerFields(XlsbRecordFields slicer) {
            slicer.Flag("showCaption", true);
            slicer.HasFlag("caption");
            slicer.HasFlag("style");
            slicer.Flag("lockedPosition", false);
            slicer.Unused(4);
            slicer.Number("startItem", 4, 0);
            slicer.Number("columnCount", 4, 1);
            slicer.Number("level", 4, 0);
            slicer.Number("rowHeight", 4);
            slicer.RequiredText("name");
            slicer.RequiredText("cache");
            slicer.Text("caption");
            slicer.Text("style");
        }

        #endregion

        #region Cache

        internal static byte[] WriteCache(OfficeXmlNode cache, long maximumBytes) {
            var tree = new XlsbRecordTree();
            tree.Write(BrtBeginSlicerCache, Array.Empty<byte>());
            var fields = new XlsbRecordFields(cache);
            CacheFields(fields);
            tree.Write(BrtBeginSlicerCacheDef, fields.Complete());
            OfficeXmlNode[] children = cache.Children().ToList().ToArray();
            // Excel writes an empty list for the cache of a table.
            if (!children.Any(static child => child.Is(Excel2010, "pivotTables"))) tree.Write(BrtSlicerCachePivotTables, new byte[4]);
            foreach (OfficeXmlNode child in children) {
                if (child.Is(Excel2010, "pivotTables")) tree.Write(BrtSlicerCachePivotTables, PivotTables(child));
                else if (child.Is(Excel2010, "data")) WriteData(tree, child);
                else if (!child.Is(Excel2010, "extLst")) throw Unsupported(child, cache);
            }
            tree.Extensions(cache, XlsbWriteLoss.Codes.Slicer, null, CacheExtensions, Excel2010);
            tree.Write(BrtEndSlicerCacheDef, Array.Empty<byte>());
            tree.Write(BrtEndSlicerCache, Array.Empty<byte>());
            return tree.ToArray(maximumBytes);
        }

        internal static OfficeXmlNode ReadCache(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options, out int skipped) {
            var tree = new XlsbRecordTree(records, options);
            OfficeXmlNode cache = CreateRoot("slicerCacheDefinition");
            Expect(tree, BrtBeginSlicerCache);
            if (tree.NextType != BrtBeginSlicerCacheDef) throw new InvalidDataException("A slicer cache has no definition.");
            var fields = new XlsbRecordFields(cache, tree.Take().Data, options);
            CacheFields(fields);
            fields.Complete();
            if (tree.NextType == BrtSlicerCachePivotTables) {
                var cursor = new XlsbBinaryCursor(tree.Take().Data);
                OfficeXmlNode tables = default;
                for (uint left = cursor.ReadUInt32(); left != 0; left--) {
                    if (tables.IsNone) tables = Append(cache, "pivotTables");
                    OfficeXmlNode table = Append(tables, "pivotTable");
                    table.SetUInt32Attribute("tabId", cursor.ReadUInt32());
                    table.SetAttribute("name", Utilities.ExcelSanitizer.EncodeAttributeXString(cursor.ReadWideString(options)));
                }
                if (cursor.Remaining != 0) throw new InvalidDataException("The pivot tables of a slicer cache have unexpected bytes.");
            }
            if (tree.NextType == BrtBeginSlicerCacheNative) ReadData(tree, cache, options);
            tree.Extensions(cache, XlsbWriteLoss.Codes.Slicer, null, CacheExtensions, Excel2010);
            Expect(tree, BrtEndSlicerCacheDef);
            Expect(tree, BrtEndSlicerCache);
            ExpectEnd(tree);
            skipped = tree.SkippedExtensions;
            return cache;
        }

        private static void CacheFields(XlsbRecordFields cache) {
            cache.RequiredText("name");
            cache.RequiredText("sourceName");
        }

        private static byte[] PivotTables(OfficeXmlNode tables) {
            using var payload = new MemoryStream();
            XlsbPayloadWriter.WriteUInt32(payload, (uint)tables.Children().Count);
            foreach (OfficeXmlNode table in tables.Children()) {
                if (!table.Is(Excel2010, "pivotTable")) throw Unsupported(table, tables);
                var fields = new XlsbRecordFields(table);
                fields.Number("tabId", 4);
                fields.RequiredText("name");
                byte[] item = fields.Complete();
                payload.Write(item, 0, item.Length);
            }
            return payload.ToArray();
        }

        private static void WriteData(XlsbRecordTree tree, OfficeXmlNode data) {
            OfficeXmlNode tabular = data.FirstChild;
            // A connection to an OLAP cube or the data model has its own records, which refer to a cache that can't be written.
            if (!tabular.Is(Excel2010, "tabular") || tabular.NextSibling.Exists) throw new NotSupportedException("Native XLSB generation supports only slicers of pivot tables with worksheet data and of tables.");
            var fields = new XlsbRecordFields(tabular);
            fields.WriteUnsigned(0U, 4);
            DataFields(fields);
            tree.Write(BrtBeginSlicerCacheNative, fields.Complete());
            bool marksEmpty = tabular.Attribute("crossFilter") != "none";
            using var payload = new MemoryStream();
            var items = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in tabular.Children()) {
                if (child.Is(Excel2010, "items")) items.AddRange(child.Children().ToList());
                else if (!IsEmptyExtensionList(child)) throw Unsupported(child, tabular);
            }
            XlsbPayloadWriter.WriteUInt32(payload, (uint)items.Count);
            foreach (OfficeXmlNode item in items) {
                if (!item.Is(Excel2010, "i")) throw Unsupported(item, tabular);
                var entry = new XlsbRecordFields(item);
                entry.Number("x", 4);
                entry.Flag("s", false);
                // The record has no such mark in a cache that doesn't show items without data in another way.
                entry.WriteBits(marksEmpty && entry.ReadBoolean("nd") == true ? 1U : 0U, 1);
                entry.Ignore("nd");
                entry.Unused(6);
                byte[] bytes = entry.Complete();
                payload.Write(bytes, 0, bytes.Length);
            }
            tree.Write(BrtSlicerCacheNativeItem, payload.ToArray());
            tree.Write(BrtEndSlicerCacheNative, Array.Empty<byte>());
        }

        private static void ReadData(XlsbRecordTree tree, OfficeXmlNode cache, XlsbImportOptions options) {
            OfficeXmlNode tabular = Append(Append(cache, "data"), "tabular");
            byte[] payload = tree.Take().Data;
            var fields = new XlsbRecordFields(tabular, payload, options);
            // Excel writes four reserved bytes first. The example in the specification has none.
            if (payload.Length == 9) fields.Padding(4);
            DataFields(fields);
            fields.Complete();
            if (tree.NextType != BrtSlicerCacheNativeItem) throw new InvalidDataException("A slicer cache has no items.");
            var cursor = new XlsbBinaryCursor(tree.Take().Data);
            uint count = cursor.ReadUInt32();
            if ((ulong)count * 5 != (ulong)cursor.Remaining) throw new InvalidDataException("The items of a slicer cache have a wrong length.");
            OfficeXmlNode items = Append(tabular, "items");
            items.SetUInt32Attribute("count", count);
            for (uint index = 0; index < count; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode item = Append(items, "i");
                item.SetUInt32Attribute("x", cursor.ReadUInt32());
                byte flags = cursor.ReadByte();
                if ((flags & 1) != 0) item.SetAttribute("s", "1");
                if ((flags & 2) != 0) item.SetAttribute("nd", "1");
            }
            tree.Extensions(tabular, XlsbWriteLoss.Codes.Slicer, null);
            Expect(tree, BrtEndSlicerCacheNative);
        }

        private static void DataFields(XlsbRecordFields data) {
            data.Number("pivotCacheId", 4);
            SortFields(data);
            data.Flag("showMissing", true);
            data.Unused(2);
        }

        private static void SortFields(XlsbRecordFields data) {
            data.BitChoice("sortOrder", 2, ("ascending", 1U), ("descending", 2U));
            data.BitChoice("crossFilter", 2, ("showItemsWithDataAtTop", 1U), ("none", 0U), ("showItemsWithNoData", 2U));
            data.Flag("customListSort", true);
        }

        private static readonly Extension[] CacheExtensions = {
            new(ExcelExtensionUris.TableSlicerCache, Excel2013, "x15", "tableSlicerCache", XlsbPivotTableCodec.Version2013, BrtBeginTableSlicerCache, BrtEndTableSlicerCache, static table => {
                table.Number("column", 4);
                table.Number("tableId", 4);
                SortFields(table);
                table.Unused(3);
            }),
            new(HideItemsUri, Excel2013, "x15", "slicerCacheHideItemsWithNoData", XlsbPivotTableCodec.Version2013, BrtSlicerCacheHideItemsWithNoData, 0, static hide => {
                // The levels are those of an OLAP hierarchy.
                if (hide.Reading) {
                    // Excel ends the record after the flag when there are no levels.
                    bool hides = hide.ReadBits(1) != 0;
                    hide.Unused(31);
                    if (hide.Remaining != 0 && hide.ReadUnsigned(4) != 0U) throw new InvalidDataException("A slicer cache hides the empty items of OLAP levels.");
                    if (!hides) hide.Element.Parent.Remove();
                    return;
                }
                if (hide.Attribute("count") is not (null or "0")) throw hide.Unsupported("count");
                hide.WriteUnsigned(1U, 4);
            }),
        };

        #endregion

        private static OfficeXmlNode CreateRoot(string name) => XlsbWorksheetMarkup.Parse(Encoding.UTF8.GetBytes(
            $"<{name} xmlns=\"{Excel2010}\" xmlns:x=\"{OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.SpreadsheetML)}\" xmlns:x15=\"{Excel2013}\"/>"));

        private static OfficeXmlNode Append(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(Excel2010, name, string.Empty));

        private static bool IsEmptyExtensionList(OfficeXmlNode node) => node.LocalName == "extLst" && node.FirstChild.IsNone;

        private static void Expect(XlsbRecordTree tree, int type) {
            if (tree.Take().Type != type) throw new InvalidDataException($"A slicer part has another record in place of {type}.");
        }

        private static void ExpectEnd(XlsbRecordTree tree) {
            if (tree.NextType != -1) throw new InvalidDataException("A slicer part has records after its end.");
        }

        private static NotSupportedException Unsupported(OfficeXmlNode child, OfficeXmlNode parent) =>
            new($"Native XLSB generation does not support '{child.LocalName}' in a {parent.LocalName} element.");
    }
}
