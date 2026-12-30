using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The lists by which a workbook names its slicer and timeline caches, and a worksheet its slicers and timelines: as future
    /// records (FRTWORKBOOK and FRTWORKSHEET, MS-XLSB 2.1.7.61 and 2.1.7.62) and as extensions of the XML elements.
    /// </summary>
    internal sealed class XlsbFilterControlKind {
        private const uint HasRelationshipId = 0x8;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        internal const string Excel2010 = XlsbFutureRecord.Excel2010;
        internal const string Excel2013 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

        /// <summary>The lists of a workbook, in the order of their records.</summary>
        internal static readonly XlsbFilterControlKind[] Workbook = {
            new(ExcelPartKind.SlicerCache, ExcelExtensionUris.WorkbookSlicerCaches, "x14:slicerCaches", "x14:slicerCache", XlsbPivotTableCodec.Version2010, 1070, 1072, 1073, 1071),
            new(ExcelPartKind.TimelineCache, ExcelExtensionUris.WorkbookTimelineCaches, "x15:timelineCacheRefs", "x15:timelineCacheRef", XlsbPivotTableCodec.Version2013, 2083, 2085, 2086, 2084),
            new(ExcelPartKind.SlicerCache, ExcelExtensionUris.WorkbookTableSlicerCaches, "x15:slicerCaches", "x14:slicerCache", XlsbPivotTableCodec.Version2013, 2075, 2076, 0, 0),
        };

        /// <summary>The lists of a worksheet, in the order of their records.</summary>
        internal static readonly XlsbFilterControlKind[] Worksheet = {
            new(ExcelPartKind.Slicers, ExcelExtensionUris.WorksheetSlicers, "x14:slicerList", "x14:slicer", XlsbPivotTableCodec.Version2010, 1079, 1081, 1082, 1080),
            new(ExcelPartKind.Slicers, ExcelExtensionUris.WorksheetTableSlicers, "x14:slicerList", "x14:slicer", XlsbPivotTableCodec.Version2013, 1079, 1081, 1082, 1080),
            new(ExcelPartKind.Timeline, ExcelExtensionUris.WorksheetTimelines, "x15:timelineRefs", "x15:timelineRef", XlsbPivotTableCodec.Version2013, 2087, 2089, 2090, 2088),
        };

        // The blocks before each list of the workbook: extended names, OLAP slicer caches, the lists themselves, workbook
        // options, decoupled caches, other pivot tables and OLAP timeline caches. After the lists come newer workbook options,
        // the data model, calculation features, external links and code services.
        private static readonly int[] WorkbookOrder = { 1036, 1113, 1070, 1117, 2048, 2051, 2080, 2083, 2075, 2091, BrtBeginDataModel, 5095, 5099, 5117 };
        private const int BrtEndBook = 132, BrtBeginDataModel = 2121, BrtEndDataModel = 2122;

        private readonly string _uri, _list, _item;
        private readonly ushort _version;
        private readonly int _beginItem, _endItem, _endList;

        private XlsbFilterControlKind(ExcelPartKind part, string uri, string list, string item, ushort version, int beginList, int beginItem, int endItem, int endList) {
            Part = part;
            _uri = uri;
            _list = list;
            _item = item;
            _version = version;
            BeginList = beginList;
            _beginItem = beginItem;
            _endItem = endItem;
            _endList = endList;
        }

        internal ExcelPartKind Part { get; }

        internal bool IsTimeline => Part is ExcelPartKind.TimelineCache or ExcelPartKind.Timeline;

        internal bool IsTableList => _uri is ExcelExtensionUris.WorkbookTableSlicerCaches or ExcelExtensionUris.WorksheetTableSlicers;

        /// <summary>The record after BrtFRTBegin.</summary>
        internal int BeginList { get; }

        internal string RelationshipType => ExcelPackagePartTypes.Get(Part).RelationshipType!;

        internal string ProjectedContentType => ExcelPackagePartTypes.Get(Part).ContentType!;

        /// <summary>Slicers and their caches are binary parts. Timelines have no records and stay XML.</summary>
        internal string ContentType => Part switch {
            ExcelPartKind.SlicerCache => "application/vnd.ms-excel.slicerCache",
            ExcelPartKind.Slicers => "application/vnd.ms-excel.slicer",
            _ => ProjectedContentType
        };

        /// <summary>Where new parts go, without their number and extension.</summary>
        internal string PartNamePrefix => Part switch {
            ExcelPartKind.SlicerCache => "xl/slicerCaches/slicerCache",
            ExcelPartKind.Slicers => "xl/slicers/slicer",
            ExcelPartKind.TimelineCache => "xl/timelineCaches/timelineCache",
            _ => "xl/timelines/timeline"
        };

        internal string PartExtension => IsTimeline ? ".xml" : ".bin";

        #region Records

        private bool Owns(XlsbRecord record) => record.Type == BeginList || record.Type == _beginItem || _endItem != 0 && record.Type == _endItem || _endList != 0 && record.Type == _endList;

        internal static bool IsRelationshipType(string type) =>
            type.EndsWith("/slicerCache", StringComparison.Ordinal) || type.EndsWith("/slicer", StringComparison.Ordinal)
            || type.EndsWith("/timelineCache", StringComparison.OrdinalIgnoreCase) || type.EndsWith("/timeline", StringComparison.OrdinalIgnoreCase)
            || type.EndsWith("/timelineCacheDefinition", StringComparison.Ordinal);

        /// <summary>The list that a record of a workbook part belongs to.</summary>
        internal static XlsbFilterControlKind? FindWorkbookKind(XlsbRecord record) => Array.Find(Workbook, kind => kind.Owns(record));

        /// <summary>The list that a record of a worksheet part belongs to, given the version of the block around it.</summary>
        internal static XlsbFilterControlKind? FindWorksheetKind(XlsbRecord record, ushort version) =>
            Array.Find(Worksheet, kind => kind._version == version && kind.Owns(record));

        /// <summary>
        /// The relationship that <paramref name="record"/> names, empty when it has no valid one, or null for the other records of the list.
        /// </summary>
        internal string? ReadReference(XlsbRecord record) {
            if (record.Type != _beginItem) return null;
            // The length of this text has two bytes, unlike that of most others in the format.
            byte[] data = record.Data;
            if (data.Length < 6 || BitConverter.ToUInt32(data, 0) != HasRelationshipId || data.Length != 6 + BitConverter.ToUInt16(data, 4) * 2) return string.Empty;
            return Encoding.Unicode.GetString(data, 6, data.Length - 6);
        }

        /// <summary>The records that name the parts with these relationships.</summary>
        internal IEnumerable<XlsbGeneratedRecord> Records(IReadOnlyCollection<string> relationshipIds) {
            if (relationshipIds.Count == 0) yield break;
            yield return new XlsbGeneratedRecord(XlsbFutureRecord.BrtFRTBegin, new byte[] { (byte)_version, (byte)(_version >> 8), 0, 0 });
            yield return new XlsbGeneratedRecord(BeginList, Array.Empty<byte>());
            foreach (string id in relationshipIds) {
                using var payload = new MemoryStream();
                XlsbPayloadWriter.WriteUInt32(payload, HasRelationshipId);
                XlsbPayloadWriter.WriteUInt16(payload, checked((ushort)id.Length));
                byte[] text = Encoding.Unicode.GetBytes(id);
                payload.Write(text, 0, text.Length);
                yield return new XlsbGeneratedRecord(_beginItem, payload.ToArray());
                if (_endItem != 0) yield return new XlsbGeneratedRecord(_endItem, Array.Empty<byte>());
            }
            if (_endList != 0) yield return new XlsbGeneratedRecord(_endList, Array.Empty<byte>());
            yield return XlsbFutureRecord.End;
        }

        /// <summary>Replaces the lists of a workbook part.</summary>
        internal static byte[] RewriteWorkbook(byte[] workbook, IReadOnlyList<(XlsbFilterControlKind Kind, string RelationshipId)> references, long maximumBytes) {
            using var input = new MemoryStream(workbook, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            int section = FindFutureSection(records);
            var pending = new Queue<XlsbFilterControlKind>(Workbook);
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            for (int index = 0; index < records.Count; index++) {
                bool block = records[index].Type == XlsbFutureRecord.BrtFRTBegin && index + 1 < records.Count;
                int next = records[block ? index + 1 : index].Type;
                if (index >= section && (block || next is BrtBeginDataModel or BrtEndBook)) {
                    int place = Array.IndexOf(WorkbookOrder, next);
                    while (pending.Count != 0 && (place < 0 || Array.IndexOf(WorkbookOrder, pending.Peek().BeginList) <= place)) {
                        XlsbFilterControlKind kind = pending.Dequeue();
                        foreach (XlsbGeneratedRecord record in kind.Records(Ids(kind))) XlsbRecordWriter.Write(output, record.Type, record.Payload);
                    }
                }
                int end = FindEnd(records, index);
                if (!block || !Workbook.Any(kind => kind.BeginList == next)) {
                    for (int item = index; item <= end; item++) XlsbRecordWriter.Write(output, records[item].Type, records[item].Data);
                }
                index = end;
            }
            return output.ToArray();

            string[] Ids(XlsbFilterControlKind kind) => references.Where(reference => reference.Kind == kind).Select(static reference => reference.RelationshipId).ToArray();
        }

        /// <summary>
        /// The first record of FRTWORKBOOK, which ends the workbook. Views have future-record blocks of their own, and those of a
        /// custom view can stand right before it.
        /// </summary>
        private static int FindFutureSection(IReadOnlyList<XlsbRecord> records) {
            const int BrtUserBookView = 397;
            int section = 0;
            bool isView = false;
            for (int index = 0; index < records.Count && records[index].Type != BrtEndBook; index = FindEnd(records, index) + 1) {
                bool block = records[index].Type == XlsbFutureRecord.BrtFRTBegin && index + 1 < records.Count;
                if (block ? !isView || Array.IndexOf(WorkbookOrder, records[index + 1].Type) >= 0 : records[index].Type == BrtBeginDataModel) {
                    isView = false;
                    continue;
                }
                isView = block || records[index].Type == BrtUserBookView;
                section = FindEnd(records, index) + 1;
            }
            return section;
        }

        // The last record of the block or data model that starts here. Other records stand alone.
        private static int FindEnd(IReadOnlyList<XlsbRecord> records, int begin) {
            if (records[begin].Type == BrtBeginDataModel) {
                for (int index = begin; index < records.Count; index++) if (records[index].Type == BrtEndDataModel) return index;
            }
            if (records[begin].Type != XlsbFutureRecord.BrtFRTBegin) return begin;
            int depth = 0;
            for (int index = begin; index < records.Count; index++) {
                if (records[index].Type == XlsbFutureRecord.BrtFRTBegin) depth++;
                else if (records[index].Type == XlsbFutureRecord.BrtFRTEnd && --depth == 0) return index;
            }
            throw new InvalidDataException("A future-record block of the XLSB workbook is not closed.");
        }

        #endregion

        #region Markup

        /// <summary>The relationship ids that the lists of a workbook or worksheet element name.</summary>
        internal IEnumerable<string> ReadMarkup(OfficeXmlNode owner) {
            (string listNamespace, string list) = Resolve(_list);
            (string itemNamespace, string item) = Resolve(_item);
            foreach (OfficeXmlNode extension in owner.Child(Spreadsheet, "extLst").Children(Spreadsheet, "ext").ToList()) {
                if (!string.Equals(extension.Attribute("uri"), _uri, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (OfficeXmlNode entry in XlsbFutureRecord.Children(extension, list, listNamespace).SelectMany(node => XlsbFutureRecord.Children(node, item, itemNamespace))) {
                    if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } id) yield return id;
                }
            }
        }

        /// <summary>Adds the list to a workbook or worksheet element.</summary>
        internal void WriteMarkup(OfficeXmlNode owner, IReadOnlyCollection<string> relationshipIds, Func<OfficeXmlNode> addExtensionList) {
            if (relationshipIds.Count == 0) return;
            OfficeXmlNode extensions = owner.Child(Spreadsheet, "extLst");
            if (extensions.IsNone) extensions = addExtensionList();
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(extensions, "ext");
            extension.SetAttribute("uri", _uri);
            OfficeXmlNode list = Append(extension, _list);
            foreach (string id in relationshipIds) Append(list, _item).SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
        }

        /// <summary>Whether an extension holds one of these lists, which <see cref="XlsbFilterControlTable"/> writes or reports.</summary>
        internal static bool IsList(OfficeXmlNode extension, XlsbFilterControlKind[] kinds) => extension.FirstChild.Exists
            && kinds.Any(kind => string.Equals(extension.Attribute("uri"), kind._uri, StringComparison.OrdinalIgnoreCase)
                && extension.Children().ToList().All(kind.HoldsOnlyReferences));

        private bool HoldsOnlyReferences(OfficeXmlNode list) {
            (string listNamespace, string listName) = Resolve(_list);
            (string itemNamespace, string itemName) = Resolve(_item);
            return list.Is(listNamespace, listName) && list.Attributes().All(XlsbEditorMarkup.IsIgnorable)
                && list.Children().ToList().All(item => item.Is(itemNamespace, itemName) && item.FirstChild.IsNone
                    && item.Attribute(OfficeXmlNamespaces.Relationships, "id") != null && item.Attributes().Count(static attribute => !XlsbEditorMarkup.IsIgnorable(attribute)) == 1);
        }

        private static OfficeXmlNode Append(OfficeXmlNode parent, string name) {
            (string space, string local) = Resolve(name);
            return parent.Append(parent.CreateElement(space, local, name.Substring(0, 3)));
        }

        private static (string Namespace, string Name) Resolve(string name) => (name.StartsWith("x14:", StringComparison.Ordinal) ? Excel2010 : Excel2013, name.Substring(4));

        #endregion
    }
}
