using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Decodes worksheet record collections after the cell table that project directly to SpreadsheetML elements, and
    /// adds those elements to <see cref="XlsbSheet.FeatureElements"/>.
    /// </summary>
    internal sealed class XlsbWorksheetFeatureReader {
        private readonly XlsbWorksheetPageBreakReader _pageBreaks;
        private readonly XlsbWorksheetIgnoredErrorReader _ignoredErrors;
        private readonly XlsbWorksheetConditionalFormattingReader _conditionalFormatting;
        private readonly XlsbExtendedConditionalFormattingReader _extendedConditionalFormatting;
        private readonly XlsbSparklineCodec _sparklines;
        private readonly XlsbWorksheetDataValidationReader _dataValidations;
        private readonly XlsbWorksheetTableReader _tables;
        private readonly XlsbWorksheetDrawingReader _drawing;
        private readonly XlsbProtectedRangeCodec _protectedRanges;
        private readonly XlsbWorksheetAnalysisCodec _analysis;
        private readonly XlsbImportOptions _options;
        private OfficeXmlNode _featureMarkup;
        private OfficeXmlNode _extensions;
        private OfficeXmlNode _sortState;
        private bool _sawSortState;
        private ushort _futureVersion;

        internal XlsbWorksheetFeatureReader(XlsbSheet sheet, XlsbWorkbook workbook, int sheetIndex, string partName, XlsbImportOptions options) {
            Sheet = sheet;
            Workbook = workbook;
            SheetIndex = sheetIndex;
            PartName = partName;
            _options = options;
            _pageBreaks = new XlsbWorksheetPageBreakReader(this);
            _ignoredErrors = new XlsbWorksheetIgnoredErrorReader(this);
            _conditionalFormatting = new XlsbWorksheetConditionalFormattingReader(this);
            _extendedConditionalFormatting = new XlsbExtendedConditionalFormattingReader(this);
            _sparklines = new XlsbSparklineCodec(this);
            _dataValidations = new XlsbWorksheetDataValidationReader(this);
            _tables = new XlsbWorksheetTableReader(this);
            _drawing = new XlsbWorksheetDrawingReader(this);
            _protectedRanges = new XlsbProtectedRangeCodec(this);
            _analysis = new XlsbWorksheetAnalysisCodec(this);
        }

        internal XlsbSheet Sheet { get; }

        internal XlsbWorkbook Workbook { get; }

        internal int SheetIndex { get; }

        internal XlsbImportOptions Options => _options;

        internal string PartName { get; }

        /// <summary>Creates a detached feature element in a tree shared by this worksheet's collections.</summary>
        internal OfficeXmlNode CreateFeature(string localName) => XlsbWorksheetMarkup.Create(FeatureMarkup(), localName);

        /// <summary>Creates a detached element of an Excel 2010 worksheet extension.</summary>
        internal OfficeXmlNode CreateExtension(string localName) => FeatureMarkup().CreateElement(XlsbFutureRecord.Excel2010, localName, "x14");

        /// <summary>The collection named <paramref name="localName"/> in the worksheet's extension <paramref name="uri"/>, added when it isn't there yet.</summary>
        internal OfficeXmlNode ExtensionGroup(string uri, string localName) {
            if (_extensions.IsNone) _extensions = CreateFeature("extLst");
            OfficeXmlNode group = XlsbFutureRecord.Groups(_extensions, localName).FirstOrDefault();
            if (group.Exists) return group;
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(_extensions, "ext");
            extension.SetAttribute("uri", uri);
            return XlsbFutureRecord.Append2010(extension, localName);
        }

        /// <summary>Adds a detached collection as the worksheet's extension <paramref name="uri"/>.</summary>
        internal void AddExtension(string uri, OfficeXmlNode collection) {
            if (_extensions.IsNone) _extensions = CreateFeature("extLst");
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(_extensions, "ext");
            extension.SetAttribute("uri", uri);
            extension.Append(collection);
        }

        private OfficeXmlNode FeatureMarkup() {
            if (_featureMarkup.IsNone) {
                OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "worksheet");
                _featureMarkup = new OfficeXmlNode(tree, tree.Root);
            }
            return _featureMarkup;
        }

        /// <summary>Consumes <paramref name="record"/> when it belongs to a decoded feature collection.</summary>
        internal bool TryRead(XlsbRecord record) =>
            _protectedRanges.TryRead(record)
            || _analysis.TryRead(record)
            || _conditionalFormatting.TryRead(record)
            || _extendedConditionalFormatting.TryRead(record)
            || _sparklines.TryRead(record)
            || _dataValidations.TryRead(record)
            || _pageBreaks.TryRead(record)
            || _ignoredErrors.TryRead(record)
            || _tables.TryRead(record)
            || _drawing.TryRead(record)
            || TryReadSortState(record)
            || TryReadPhoneticSettings(record)
            || TryReadHeaderPictures(record)
            || TryReadCommentDrawing(record)
            || TryReadFilterControls(record);

        private bool TryReadFilterControls(XlsbRecord record) {
            // The version of the block tells slicers of pivot tables from those of tables.
            if (record.Type == XlsbFutureRecord.BrtFRTBegin && record.Data.Length >= 2) _futureVersion = BitConverter.ToUInt16(record.Data, 0);
            if (XlsbFilterControlKind.FindWorksheetKind(record, _futureVersion) is not { } kind) return false;
            if (kind.ReadReference(record) is { } id) Sheet.FilterControlIds.Add((kind, id));
            return true;
        }

        private bool TryReadSortState(XlsbRecord record) {
            if (record.Type is < XlsbSortStateCodec.BrtBeginSortState or > XlsbSortStateCodec.BrtEndSortCond) return false;
            if (record.Type == XlsbSortStateCodec.BrtBeginSortState && _sawSortState) throw new InvalidDataException($"The worksheet part '{PartName}' contains more than one sort order.");
            if (!XlsbSortStateCodec.TryRead(record, ref _sortState, PartName, _options)) {
                Sheet.HasUnprojectedSortState = true;
                Workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-sort-state-partial", OfficeDiagnosticSeverity.Warning,
                    $"Kept a sort condition of worksheet '{Sheet.Name}' as a native record because it uses an unknown sort target.", PartName));
            }
            if (record.Type == XlsbSortStateCodec.BrtEndSortState) {
                _sawSortState = true;
                if (Sheet.AutoFilter != null && Contains(Sheet.AutoFilter.Range, _sortState.Attribute("ref")!)) Sheet.AutoFilter.SortState = _sortState;
                else Sheet.AddFeatureElement(_sortState);
                _sortState = default;
            }
            return true;
        }

        private bool TryReadPhoneticSettings(XlsbRecord record) {
            if (record.Type != XlsbPhoneticSettingsCodec.BrtPhoneticInfo) return false;
            OfficeXmlNode settings = CreateFeature(XlsbPhoneticSettingsCodec.ElementName);
            if (!XlsbPhoneticSettingsCodec.TryRead(record, settings)) return false;
            Sheet.AddFeatureElement(settings);
            return true;
        }

        private bool TryReadHeaderPictures(XlsbRecord record) {
            if (record.Type != XlsbWorksheetHeaderPictures.BrtLegacyDrawingHF || Sheet.HeaderPicturesRelationshipId != null) return false;
            var cursor = new XlsbBinaryCursor(record.Data);
            string id = cursor.ReadWideString(255);
            if (cursor.Remaining != 0 || !Sheet.Relationships.TryGetValue(id, out var relationship) || relationship.IsExternal
                || relationship.Type != XlsbCommentRelationships.VmlDrawing) return false;
            Sheet.HeaderPicturesRelationshipId = id;
            OfficeXmlNode reference = CreateFeature(XlsbWorksheetHeaderPictures.ElementName);
            reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
            Sheet.AddFeatureElement(reference);
            return true;
        }

        private static bool Contains(XlsbCellRange range, string reference) =>
            XlsbPayloadWriter.TryParseRange(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
            && firstRow >= range.FirstRow && lastRow <= range.LastRow && firstColumn >= range.FirstColumn && lastColumn <= range.LastColumn;

        /// <summary>
        /// Consumes BrtLegacyDrawing (MS-XLSB 2.4.703) when the worksheet has a Comments part and the record names its
        /// VML drawing; the comments projection then owns both parts. Other legacy drawings stay preserved records.
        /// </summary>
        private bool TryReadCommentDrawing(XlsbRecord record) {
            const int BrtLegacyDrawing = 551;
            if (record.Type != BrtLegacyDrawing) return false;
            Sheet.HasOtherLegacyDrawing = true;
            if (!Sheet.Relationships.Values.Any(item => item.Type == XlsbCommentRelationships.Comments && !item.IsExternal)) {
                try {
                    var other = new XlsbBinaryCursor(record.Data);
                    string otherId = other.ReadWideString(255);
                    if (other.Remaining == 0 && Sheet.Relationships.TryGetValue(otherId, out var target) && !target.IsExternal && target.Type == XlsbCommentRelationships.VmlDrawing)
                        Sheet.OtherLegacyDrawingId = otherId;
                } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
                }
                return false;
            }
            var cursor = new XlsbBinaryCursor(record.Data);
            string id = cursor.ReadWideString(255);
            if (cursor.Remaining != 0) throw new InvalidDataException($"BrtLegacyDrawing in '{PartName}' has an unexpected payload.");
            if (!Sheet.Relationships.TryGetValue(id, out var relationship) || relationship.IsExternal
                || relationship.Type != XlsbCommentRelationships.VmlDrawing) return false;
            if (Sheet.LegacyDrawingRelationshipId != null) throw new InvalidDataException($"The worksheet part '{PartName}' contains more than one BrtLegacyDrawing record.");
            Sheet.LegacyDrawingRelationshipId = id;
            Sheet.HasOtherLegacyDrawing = false;
            return true;
        }

        /// <summary>Called after the last worksheet record; throws when a collection is still open.</summary>
        internal void Complete() {
            _protectedRanges.Complete();
            _analysis.Complete();
            _conditionalFormatting.Complete();
            _extendedConditionalFormatting.Complete();
            _sparklines.Complete();
            _pageBreaks.Complete();
            _ignoredErrors.Complete();
            _dataValidations.Complete();
            _tables.Complete();
            if (_sortState.Exists) throw new InvalidDataException($"The worksheet part '{PartName}' ends inside its sort order.");
            if (_extensions.Exists) Sheet.AddFeatureElement(_extensions); // the last child of a worksheet
        }

        /// <summary>
        /// Decodes the cce/rgce/cb/rgcb layout of a DVParsedFormula, CFParsedFormula or similar structure at
        /// <paramref name="offset"/> and advances past it. Returns null when the tokens cannot be shown as text.
        /// </summary>
        /// <remarks>Pass the zero-based <paramref name="relativeAnchor"/> cell when the structure stores relative references as
        /// PtgRefN/PtgAreaN offsets from it, as data validation and conditional formatting formulas do.</remarks>
        internal string? ReadFormula(byte[] payload, ref int offset, (int Row, int Column)? relativeAnchor = null) {
            if (offset > payload.Length - 4) throw new InvalidDataException($"A formula in '{PartName}' is truncated.");
            int cce = checked((int)BitConverter.ToUInt32(payload, offset));
            offset += 4;
            if (cce < 0 || offset > payload.Length - cce - 4) throw new InvalidDataException($"A formula in '{PartName}' is truncated.");
            byte[] tokens = new byte[cce];
            Buffer.BlockCopy(payload, offset, tokens, 0, cce);
            offset += cce;
            int cb = checked((int)BitConverter.ToUInt32(payload, offset));
            offset += 4;
            if (cb < 0 || offset > payload.Length - cb) throw new InvalidDataException($"A formula in '{PartName}' is truncated.");
            byte[] extra = new byte[cb];
            Buffer.BlockCopy(payload, offset, extra, 0, cb);
            offset += cb;
            if (cce == 0) return string.Empty;
            if (relativeAnchor.HasValue) {
                try {
                    XlsbRelativeReferenceTokens.ToCoordinates(tokens, relativeAnchor.Value.Row, relativeAnchor.Value.Column);
                } catch (NotSupportedException) {
                    return null;
                }
            }
            return XlsbFormulaTextReader.TryRead(tokens, out string? text, Workbook, SheetIndex, extra) ? text : null;
        }

        internal static XlsbCellRange ReadRfX(byte[] payload, ref int offset, string partName) {
            if (offset > payload.Length - 16) throw new InvalidDataException($"A range in '{partName}' is truncated.");
            uint firstRow = BitConverter.ToUInt32(payload, offset);
            uint lastRow = BitConverter.ToUInt32(payload, offset + 4);
            uint firstColumn = BitConverter.ToUInt32(payload, offset + 8);
            uint lastColumn = BitConverter.ToUInt32(payload, offset + 12);
            offset += 16;
            if (firstRow > lastRow || lastRow >= 1_048_576U || firstColumn > lastColumn || lastColumn >= 16_384U) {
                throw new InvalidDataException($"A range in '{partName}' is outside the worksheet.");
            }
            return new XlsbCellRange(checked((int)firstRow + 1), checked((int)lastRow + 1), checked((int)firstColumn + 1), checked((int)lastColumn + 1));
        }

        /// <summary>Reads an UncheckedSqRfX (MS-XLSB 2.5.156) as the space-separated A1 list SpreadsheetML uses.</summary>
        internal static string ReadSqRfX(byte[] payload, ref int offset, string partName) {
            if (offset > payload.Length - 4) throw new InvalidDataException($"A range list in '{partName}' is truncated.");
            int count = BitConverter.ToInt32(payload, offset);
            offset += 4;
            if (count < 0 || count > (payload.Length - offset) / 16) throw new InvalidDataException($"A range list in '{partName}' is invalid.");
            var parts = new string[count];
            for (int index = 0; index < count; index++) parts[index] = ReadRfX(payload, ref offset, partName).ToA1Reference();
            return string.Join(" ", parts);
        }
    }
}
