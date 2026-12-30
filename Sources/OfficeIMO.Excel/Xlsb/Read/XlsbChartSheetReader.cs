using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>Reads the records of a chart sheet (MS-XLSB 2.1.7.7) into the SpreadsheetML elements that hold the same settings.</summary>
    internal static class XlsbChartSheetReader {
        internal const int BrtBeginSheet = 129, BrtEndSheet = 130, BrtBeginCsViews = 139, BrtEndCsViews = 140, BrtBeginCsView = 141, BrtEndCsView = 142,
            BrtMargins = 476, BrtBeginHeaderFooter = 479, BrtEndHeaderFooter = 480, BrtDrawing = 550, BrtLegacyDrawingHF = 552,
            BrtCsProp = 651, BrtCsPageSetup = 652, BrtBeginUserCsViews = 653, BrtEndUserCsViews = 654, BrtCsProtection = 669, BrtCsProtectionIso = 679;
        internal const string Properties = "sheetPr", Views = "sheetViews", Protection = "sheetProtection";

        // MS-XLSB 2.4.38 calls the bit beside fSelected unused, but Excel sets it when the chart follows the size of the window.
        internal const int SelectedFlag = 0x0001, ZoomToFitFlag = 0x0002;

        private const int BrtFRTBegin = 35, BrtFRTEnd = 36;

        /// <summary>The elements the reader and the writer know, in schema order.</summary>
        internal static readonly string[] Elements = {
            Properties, Views, Protection, XlsbWorksheetPrintSettingsProjector.Margins, XlsbWorksheetPrintSettingsProjector.Setup,
            XlsbWorksheetPrintSettingsProjector.Headers, "drawing", Write.XlsbWorksheetHeaderPictures.ElementName
        };

        /// <summary>Fills <see cref="XlsbSheet.ChartSheet"/>; <paramref name="preserve"/> gets the records that stay native only.</summary>
        internal static void Read(IReadOnlyList<XlsbRecord> records, XlsbSheet sheet, XlsbImportOptions options, Action<XlsbRecord> preserve) {
            OfficeXmlNode root = XlsbWorksheetMarkup.CreateRoot("chartsheet");
            var elements = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            XlsbPasswordHash? password = null;
            int skipUntil = 0;
            for (int index = 1; index < records.Count - 1; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                XlsbRecord record = records[index];
                // Custom views repeat the print settings, and newer records say what they belong to themselves.
                if (skipUntil == 0) skipUntil = record.Type switch { BrtBeginUserCsViews => BrtEndUserCsViews, BrtFRTBegin => BrtFRTEnd, _ => 0 };
                if (skipUntil != 0) {
                    if (record.Type == skipUntil) skipUntil = 0;
                    preserve(record);
                    continue;
                }
                if (record.Type is BrtBeginCsViews or BrtEndCsViews or BrtEndCsView or BrtEndHeaderFooter) continue;
                try {
                    if (!TryRead(record)) preserve(record);
                } catch (Exception exception) when (record.Type != BrtDrawing && (exception is InvalidDataException or EndOfStreamException)) {
                    preserve(record);
                }
            }
            foreach (string name in Elements) {
                if (elements.TryGetValue(name, out OfficeXmlNode element)) root.Append(element);
            }
            sheet.ChartSheet = root;

            bool TryRead(XlsbRecord record) {
                var cursor = new XlsbBinaryCursor(record.Data);
                switch (record.Type) {
                    case BrtCsProp: Add(ReadProperties(record, cursor)); return true;
                    case BrtBeginCsView: return ReadView(record, cursor);
                    case BrtCsProtectionIso:
                        uint spinCount = cursor.ReadUInt32();
                        cursor.Skip(8);
                        password = XlsbPasswordHash.Read(cursor, spinCount);
                        return true;
                    case BrtCsProtection:
                        // Excel writes this record for every chart sheet, with nothing set when the sheet isn't protected.
                        OfficeXmlNode protection = ReadProtection(record, cursor);
                        if (protection.HasAttributes) Add(protection);
                        return true;
                    case BrtMargins: Add(XlsbWorksheetPrintSettingsProjector.Create(root, XlsbWorksheetPrintSettingsReader.ReadMargins(record))); return true;
                    case BrtCsPageSetup: Add(ReadPageSetup(record, cursor)); return true;
                    case BrtBeginHeaderFooter: Add(XlsbWorksheetPrintSettingsProjector.Create(root, XlsbWorksheetPrintSettingsReader.ReadHeaderFooter(record))); return true;
                    case BrtDrawing:
                        if (sheet.DrawingRelationshipId != null) throw new InvalidDataException("Duplicate chart-sheet drawing record.");
                        sheet.DrawingRelationshipId = cursor.ReadWideString(options);
                        End(record, cursor);
                        Add(CreateReference("drawing", sheet.DrawingRelationshipId));
                        return true;
                    case BrtLegacyDrawingHF:
                        string pictures = cursor.ReadWideString(options);
                        End(record, cursor);
                        if (!HasRelationship(sheet, pictures, XlsbCommentRelationships.VmlDrawing)) return false;
                        Add(CreateReference(Write.XlsbWorksheetHeaderPictures.ElementName, pictures));
                        sheet.HeaderPicturesRelationshipId = pictures;
                        return true;
                    default: return false;
                }
            }

            void Add(OfficeXmlNode element) {
                if (elements.ContainsKey(element.LocalName)) throw new InvalidDataException($"Chart sheet '{sheet.Name}' repeats its '{element.LocalName}' settings.");
                elements.Add(element.LocalName, element);
            }

            OfficeXmlNode CreateReference(string name, string id) {
                OfficeXmlNode element = XlsbWorksheetMarkup.Create(root, name);
                element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                return element;
            }

            OfficeXmlNode ReadProperties(XlsbRecord record, XlsbBinaryCursor cursor) {
                bool published = (cursor.ReadUInt16() & 1) != 0;
                XlsbColor color = XlsbWorksheetPropertiesReader.ReadTabColor(cursor, record);
                string codeName = cursor.ReadWideString(options);
                End(record, cursor);
                OfficeXmlNode element = XlsbWorksheetMarkup.Create(root, Properties);
                if (!published) element.SetBooleanAttribute("published", false);
                if (codeName.Length != 0) element.SetAttribute("codeName", codeName);
                if (color.Type != 0) XlsbWorksheetPropertiesProjector.ApplyColor(XlsbWorksheetMarkup.Append(element, "tabColor"), color);
                return element;
            }

            // The model has one workbook window. Views of further windows stay in the native part.
            bool ReadView(XlsbRecord record, XlsbBinaryCursor cursor) {
                ushort flags = cursor.ReadUInt16();
                uint scale = cursor.ReadUInt32(), window = cursor.ReadUInt32();
                End(record, cursor);
                if (window != 0U || elements.ContainsKey(Views)) return false;
                OfficeXmlNode views = XlsbWorksheetMarkup.Create(root, Views);
                OfficeXmlNode view = XlsbWorksheetMarkup.Append(views, "sheetView");
                sheet.TabSelected = (flags & SelectedFlag) != 0;
                if (sheet.TabSelected == true) view.SetBooleanAttribute("tabSelected", true);
                if (scale is >= 10U and <= 400U) view.SetUInt32Attribute("zoomScale", scale);
                view.SetUInt32Attribute("workbookViewId", 0U);
                if ((flags & ZoomToFitFlag) != 0) view.SetBooleanAttribute("zoomToFit", true);
                Add(views);
                return true;
            }

            OfficeXmlNode ReadProtection(XlsbRecord record, XlsbBinaryCursor cursor) {
                ushort legacy = cursor.ReadUInt16();
                bool content = XlsbBinaryValueReader.ReadUInt32Boolean(cursor, record, "fLocked"), objects = XlsbBinaryValueReader.ReadUInt32Boolean(cursor, record, "fObjects");
                End(record, cursor);
                OfficeXmlNode element = XlsbWorksheetMarkup.Create(root, Protection);
                (password ?? new XlsbPasswordHash(legacy)).Apply(element, "password");
                if (content) element.SetBooleanAttribute("content", true);
                if (objects) element.SetBooleanAttribute("objects", true);
                return element;
            }

            OfficeXmlNode ReadPageSetup(XlsbRecord record, XlsbBinaryCursor cursor) {
                uint paper = cursor.ReadUInt32(), horizontalDpi = cursor.ReadUInt32(), verticalDpi = cursor.ReadUInt32(), copies = cursor.ReadUInt32();
                short firstPage = cursor.ReadInt16();
                ushort flags = cursor.ReadUInt16();
                string? printer = XlsbBinaryValueReader.ReadNullableWideString(cursor, 260);
                End(record, cursor);
                if (paper >= int.MaxValue || copies > 32_767U) throw new InvalidDataException("A chart sheet has invalid page settings.");
                OfficeXmlNode element = XlsbWorksheetMarkup.Create(root, XlsbWorksheetPrintSettingsProjector.Setup);
                // 0 is a size that the printer defines; without the attribute the size would be Letter.
                element.SetUInt32Attribute("paperSize", paper);
                if ((flags & 0x0010) != 0 && firstPage >= 0) element.SetUInt32Attribute("firstPageNumber", (uint)firstPage);
                element.SetAttribute("orientation", (flags & 0x0008) != 0 ? "default" : (flags & 0x0001) != 0 ? "landscape" : "portrait");
                if ((flags & 0x0004) != 0) element.SetBooleanAttribute("blackAndWhite", true);
                if ((flags & 0x0020) != 0) element.SetBooleanAttribute("draft", true);
                if ((flags & 0x0010) != 0) element.SetBooleanAttribute("useFirstPageNumber", true);
                // Excel leaves out the defaults of these three.
                if (horizontalDpi is not (0U or 600U)) element.SetUInt32Attribute("horizontalDpi", horizontalDpi);
                if (verticalDpi is not (0U or 600U)) element.SetUInt32Attribute("verticalDpi", verticalDpi);
                if (copies > 1U) element.SetUInt32Attribute("copies", copies);
                if (!string.IsNullOrEmpty(printer)) {
                    if (!HasRelationship(sheet, printer!, Write.XlsbWorksheetPrinterSettings.RelationshipType)) throw new InvalidDataException("A chart sheet refers to missing printer settings.");
                    element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", printer);
                }
                return element;
            }
        }

        private static bool HasRelationship(XlsbSheet sheet, string id, string type) =>
            sheet.Relationships.TryGetValue(id, out XlsbPackageRelationship? relationship) && !relationship.IsExternal && relationship.Type == type;

        private static void End(XlsbRecord record, XlsbBinaryCursor cursor) {
            if (cursor.Remaining != 0) throw new InvalidDataException($"Record {record.Type} of a chart sheet has {cursor.Remaining} unexpected trailing bytes.");
        }
    }
}
