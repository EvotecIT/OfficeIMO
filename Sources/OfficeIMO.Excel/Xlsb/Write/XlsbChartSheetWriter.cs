using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using static OfficeIMO.Excel.Xlsb.Read.XlsbChartSheetReader;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Writes the records of a chart sheet (MS-XLSB 2.1.7.7) from its SpreadsheetML. The drawing with the chart, the header
    /// pictures and the printer settings are the same parts in both formats.
    /// </summary>
    internal static class XlsbChartSheetWriter {
        internal const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chartsheet";
        internal const string ContentType = "application/vnd.ms-excel.chartsheet";

        private static readonly HashSet<string> NoRelationships = new(StringComparer.Ordinal);
        private static readonly HashSet<string> Images = new(StringComparer.Ordinal) { OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image" };

        // The records of each element and what a save reports when it can't write them.
        private static readonly Dictionary<string, (int Begin, int End, string Code)> Records = new(StringComparer.Ordinal) {
            [Properties] = (BrtCsProp, BrtCsProp, XlsbWriteLoss.Codes.SheetProperties),
            [Views] = (BrtBeginCsViews, BrtEndCsViews, XlsbWriteLoss.Codes.SheetProperties),
            [Protection] = (BrtCsProtection, BrtCsProtection, XlsbWriteLoss.Codes.SheetProtection),
            [XlsbWorksheetPrintSettingsProjector.Margins] = (BrtMargins, BrtMargins, XlsbWriteLoss.Codes.PrintSettings),
            [XlsbWorksheetPrintSettingsProjector.Setup] = (BrtCsPageSetup, BrtCsPageSetup, XlsbWriteLoss.Codes.PrintSettings),
            [XlsbWorksheetPrintSettingsProjector.Headers] = (BrtBeginHeaderFooter, BrtEndHeaderFooter, XlsbWriteLoss.Codes.PrintSettings),
            ["drawing"] = (BrtDrawing, BrtDrawing, XlsbWriteLoss.Codes.Drawing),
            [XlsbWorksheetHeaderPictures.ElementName] = (BrtLegacyDrawingHF, BrtLegacyDrawingHF, XlsbWriteLoss.Codes.Drawing),
        };

        /// <summary>The elements that name a related part, and the relationship type of that part.</summary>
        private static readonly (string Element, string Type)[] Links = {
            ("drawing", XlsbWorksheetDrawingWriter.DrawingRelationshipType),
            (XlsbWorksheetHeaderPictures.ElementName, XlsbCommentRelationships.VmlDrawing),
            (XlsbWorksheetPrintSettingsProjector.Setup, XlsbWorksheetPrinterSettings.RelationshipType),
        };

        /// <summary>Creates the part of a new chart sheet. Throws when its drawing can't be written, because a chart sheet has to have one.</summary>
        /// <param name="sheet">The chart sheet.</param>
        /// <param name="name">The name of its tab.</param>
        /// <param name="parts">Receives the related parts.</param>
        /// <param name="maximumBytes">The largest part to create.</param>
        /// <param name="codeName">The name of its VBA module, when the save assigns one.</param>
        internal static byte[] Create(ExcelPartRef sheet, string name, XlsbWorksheetPackageParts parts, long maximumBytes, string? codeName = null) {
            OfficeXmlNode root = sheet.Root;
            ReportUnsupported(sheet, name, projected: null);
            if (LinkId(root, "drawing") == null) throw new NotSupportedException($"Chart sheet '{name}' has no drawing, so native XLSB generation can't write it.");
            var ids = new Dictionary<string, string?>(StringComparer.Ordinal);
            foreach ((string element, string type) in Links) {
                XlsbWorksheetPackageParts.Snapshot before = parts.Mark();
                if (element == "drawing") ids[element] = Copy(sheet, name, element, type, parts);
                else if (!XlsbWriteLoss.TryWrite(Records[element].Code, null, () => ids[element] = Copy(sheet, name, element, type, parts))) parts.Restore(before);
            }

            using var output = new ExcelMemoryLimitStream(maximumBytes);
            XlsbRecordWriter.Write(output, BrtBeginSheet);
            foreach (string element in Elements) {
                ids.TryGetValue(element, out string? id);
                IReadOnlyList<XlsbGeneratedRecord> records = Array.Empty<XlsbGeneratedRecord>();
                // Without its drawing the whole chart sheet is left out, which is up to the caller.
                if (element == "drawing") records = Encode(root, element, name, id);
                else XlsbWriteLoss.TryWrite(Records[element].Code, null, () => records = Encode(root, element, name, id, codeName));
                // Every chart sheet has a view.
                if (records.Count == 0 && element == Views) records = EncodeViews(default, name);
                foreach (XlsbGeneratedRecord record in records) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
            XlsbRecordWriter.Write(output, BrtEndSheet);
            return output.ToArray();
        }

        /// <summary>Writes the edited settings of a loaded chart sheet over its <paramref name="original"/> records. Everything else stays as it was.</summary>
        internal static byte[] Rewrite(ExcelPartRef sheet, string name, XlsbSheet source, byte[] original, XlsbRewriteParts package, long maximumBytes) {
            OfficeXmlNode root = sheet.Root, loaded = source.ChartSheet;
            ReportUnsupported(sheet, name, loaded);
            Dictionary<string, string?> before = Links.ToDictionary(static link => link.Element, link => LinkId(loaded, link.Element)), after = new(before);
            var changed = Links.Where(link => LinkId(root, link.Element) is var id && (id != before[link.Element]
                || id != null && !package.IsUnedited(sheet.GetPartById(id)))).ToArray();
            if (changed.Length != 0) {
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Drawing, null, () => {
                    string[] removed = changed.Select(link => before[link.Element]).OfType<string>().ToArray();
                    XlsbWorksheetPackageParts parts = package.Open(source.PartName!, source.Relationships.Keys, removed);
                    var ids = changed.ToDictionary(static link => link.Element, link => Copy(sheet, name, link.Element, link.Type, parts));
                    if (ids.TryGetValue("drawing", out string? drawing) && drawing == null) throw new NotSupportedException($"Native XLSB rewriting cannot remove the drawing of chart sheet '{name}'.");
                    package.Commit(parts, removed);
                    foreach (var item in ids) after[item.Key] = item.Value;
                });
            }

            var edits = new List<XlsbRecordBlockEdit>();
            byte[]? view = null;
            foreach (string element in Elements) {
                (int begin, int end, string code) = Records[element];
                before.TryGetValue(element, out string? loadedId);
                after.TryGetValue(element, out string? id);
                XlsbWriteLoss.TryWrite(code, null, () => {
                    IReadOnlyList<XlsbGeneratedRecord> current = Encode(root, element, name, id), old = Encode(loaded, element, name, loadedId);
                    if (current.Count == old.Count && current.Zip(old, static (left, right) => left.Type == right.Type && left.Payload.SequenceEqual(right.Payload)).All(static same => same)) return;
                    if (element == Views) {
                        // The model has one view; those of other windows stay.
                        if (old.Count == 0) throw new NotSupportedException($"Native XLSB rewriting cannot change the view of chart sheet '{name}', which could not be read.");
                        view = (current.Count == 0 ? EncodeViews(default, name) : current)[1].Payload;
                    } else if (element == Protection) {
                        edits.Add(new XlsbRecordBlockEdit(BrtCsProtectionIso, BrtCsProtectionIso, current.Where(static record => record.Type == BrtCsProtectionIso).ToArray()));
                        edits.Add(new XlsbRecordBlockEdit(begin, end, current.Where(static record => record.Type == BrtCsProtection).ToArray()));
                    } else {
                        edits.Add(new XlsbRecordBlockEdit(begin, end, current));
                    }
                });
            }
            byte[] part = XlsbRecordBlockEdit.Apply(original, edits, maximumBytes);
            return view == null ? part : ReplaceView(part, view, maximumBytes);
        }

        private static byte[] ReplaceView(byte[] part, byte[] view, long maximumBytes) {
            using var input = new MemoryStream(part, writable: false);
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            bool replaced = false;
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(input)) {
                bool replace = !replaced && record.Type == BrtBeginCsView && record.Data.Length == view.Length && BitConverter.ToUInt32(record.Data, 6) == 0U;
                replaced |= replace;
                XlsbRecordWriter.Write(output, record.Type, replace ? view : record.Data);
            }
            return output.ToArray();
        }

        private static string? LinkId(OfficeXmlNode root, string element) =>
            XlsbWorksheetMarkup.Child(root, element).Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id ? id : null;

        private static string? Copy(ExcelPartRef sheet, string name, string element, string type, XlsbWorksheetPackageParts parts) {
            if (LinkId(sheet.Root, element) is not string id) return null;
            ExcelPartRef part = sheet.GetPartById(id);
            // Excel ignores a page setup whose printer settings are gone.
            if (part.IsNone && element == XlsbWorksheetPrintSettingsProjector.Setup) return null;
            if (part.IsNone || part.NormalizedRelationshipType != type) throw new NotSupportedException($"Native XLSB generation found an invalid '{element}' reference on chart sheet '{name}'.");
            string location = $" on chart sheet '{name}'";
            XlsbPartGraphCopier copier = element == "drawing" ? XlsbWorksheetDrawingWriter.CreateCopier(parts, location)
                : new XlsbPartGraphCopier(parts, part.Kind == ExcelPartKind.VmlDrawing ? Images : NoRelationships, part.Kind == ExcelPartKind.VmlDrawing ? Images : NoRelationships, element, location);
            return parts.AddRelationship(type, copier.Copy(part), id);
        }

        // A loaded chart sheet keeps its native records for whatever the model doesn't show, so only what was added counts.
        private static void ReportUnsupported(ExcelPartRef sheet, string name, OfficeXmlNode? projected) {
            var linked = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode child in sheet.Root.Children()) {
                if (child.Attribute(OfficeXmlNamespaces.Relationships, "id") is string id) linked.Add(id);
                if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML || Array.IndexOf(Elements, child.LocalName) < 0 || projected == null && sheet.Root.Children(OfficeXmlNamespaces.SpreadsheetML, child.LocalName).Count > 1)
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.PackagePart, null, $"Native XLSB saving does not support '{child.LocalName}' on chart sheet '{name}'.");
            }
            foreach (var (id, part) in sheet.Parts) {
                if (!linked.Contains(id)) XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.PackagePart, null, $"Native XLSB saving does not support a '{part.ContentType}' part on chart sheet '{name}'.");
            }
        }

        private static IReadOnlyList<XlsbGeneratedRecord> Encode(OfficeXmlNode root, string name, string sheetName, string? relationshipId, string? codeName = null) {
            OfficeXmlNode element = XlsbWorksheetMarkup.Child(root, name);
            if (element.IsNone && !(name == Properties && codeName != null)) return Array.Empty<XlsbGeneratedRecord>();
            using var payload = new MemoryStream();
            switch (name) {
                case Properties:
                    CheckAttributes(element, sheetName, "published", "codeName");
                    XlsbPayloadWriter.WriteUInt16(payload, (ushort)(XlsbWorkbookMarkup.ReadBoolean(element, "published") == false ? 0 : 1));
                    XlsbWorksheetPropertiesWriter.WriteColor(payload, XlsbWorksheetMarkup.Child(element, "tabColor"), sheetName);
                    string text = codeName ?? element.Attribute("codeName") ?? string.Empty;
                    if (text.Length > 31) throw new NotSupportedException($"Native XLSB generation supports VBA object code names up to 31 characters, but chart sheet '{sheetName}' has a longer one.");
                    XlsbPayloadWriter.WriteWideString(payload, text);
                    return One(BrtCsProp);
                case Views: return EncodeViews(element, sheetName);
                case Protection: return EncodeProtection(element, sheetName);
                case XlsbWorksheetPrintSettingsProjector.Setup:
                    WritePageSetup(payload, element, sheetName, relationshipId);
                    return One(BrtCsPageSetup);
                case XlsbWorksheetPrintSettingsProjector.Margins or XlsbWorksheetPrintSettingsProjector.Headers:
                    return XlsbWorksheetPrintSettingsWriter.CreateRecords(root, name, sheetName, printerSettingsId: null);
                default:
                    if (relationshipId == null) return Array.Empty<XlsbGeneratedRecord>();
                    if (name == "drawing") return new[] { XlsbWorksheetDrawingWriter.Create(relationshipId) };
                    XlsbPayloadWriter.WriteWideString(payload, relationshipId);
                    return One(BrtLegacyDrawingHF);
            }

            XlsbGeneratedRecord[] One(int type) => new[] { new XlsbGeneratedRecord(type, payload.ToArray()) };
        }

        private static IReadOnlyList<XlsbGeneratedRecord> EncodeViews(OfficeXmlNode views, string sheetName) {
            var result = new List<XlsbGeneratedRecord> { new(BrtBeginCsViews, Array.Empty<byte>()) };
            foreach (OfficeXmlNode view in views.Children()) {
                if (!view.Is(OfficeXmlNamespaces.SpreadsheetML, "sheetView")) throw Unsupported(view.LocalName, sheetName);
                CheckAttributes(view, sheetName, "tabSelected", "zoomScale", "workbookViewId", "zoomToFit");
                uint scale = XlsbWorkbookMarkup.ReadUInt32(view, "zoomScale") ?? 100U;
                if (scale != 0U && scale is < 10U or > 400U) throw Unsupported("zoomScale", sheetName);
                AddView((XlsbWorkbookMarkup.ReadBoolean(view, "tabSelected") == true ? SelectedFlag : 0) | (XlsbWorkbookMarkup.ReadBoolean(view, "zoomToFit") == true ? ZoomToFitFlag : 0),
                    scale, XlsbWorkbookMarkup.ReadUInt32(view, "workbookViewId") ?? 0U);
            }
            if (result.Count == 1) AddView(0, 100U, 0U);
            result.Add(new XlsbGeneratedRecord(BrtEndCsViews, Array.Empty<byte>()));
            return result;

            void AddView(int flags, uint scale, uint window) {
                using var payload = new MemoryStream(10);
                XlsbPayloadWriter.WriteUInt16(payload, (ushort)flags);
                XlsbPayloadWriter.WriteUInt32(payload, scale);
                XlsbPayloadWriter.WriteUInt32(payload, window);
                result.Add(new XlsbGeneratedRecord(BrtBeginCsView, payload.ToArray()));
                result.Add(new XlsbGeneratedRecord(BrtEndCsView, Array.Empty<byte>()));
            }
        }

        private static IReadOnlyList<XlsbGeneratedRecord> EncodeProtection(OfficeXmlNode element, string sheetName) {
            CheckAttributes(element, sheetName, ExcelProtectionHash.StrongHashAttributes.Concat(new[] { "password", "content", "objects" }).ToArray());
            XlsbPasswordHash password = XlsbPasswordHash.FromMarkup(element, "password", $"chart sheet '{sheetName}'");
            var result = new List<XlsbGeneratedRecord>();
            using var payload = new MemoryStream();
            if (password.Hash != null) {
                XlsbPayloadWriter.WriteUInt32(payload, password.SpinCount);
                WriteLocks();
                password.Write(payload);
                result.Add(new XlsbGeneratedRecord(BrtCsProtectionIso, payload.ToArray()));
                payload.SetLength(0);
            }
            XlsbPayloadWriter.WriteUInt16(payload, password.Legacy);
            WriteLocks();
            result.Add(new XlsbGeneratedRecord(BrtCsProtection, payload.ToArray()));
            return result;

            void WriteLocks() {
                XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadBoolean(element, "content") == true ? 1U : 0U);
                XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadBoolean(element, "objects") == true ? 1U : 0U);
            }
        }

        private static void WritePageSetup(Stream payload, OfficeXmlNode element, string sheetName, string? printerSettingsId) {
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                // The relationship id is settled with the part it names.
                if (XlsbEditorMarkup.IsIgnorable(attribute) || attribute.LocalName == "id" && element.HasAttribute(OfficeXmlNamespaces.Relationships, "id")) continue;
                if (attribute.NamespaceUri.Length != 0 || attribute.LocalName is not ("paperSize" or "firstPageNumber" or "orientation" or "usePrinterDefaults"
                    or "blackAndWhite" or "draft" or "useFirstPageNumber" or "horizontalDpi" or "verticalDpi" or "copies")) throw Unsupported(attribute.LocalName, sheetName);
            }
            uint paper = XlsbWorkbookMarkup.ReadUInt32(element, "paperSize") ?? 1U, copies = XlsbWorkbookMarkup.ReadUInt32(element, "copies") ?? 1U;
            uint firstPage = XlsbWorkbookMarkup.ReadUInt32(element, "firstPageNumber") ?? 1U;
            if (paper is >= 119U and < 256U or >= int.MaxValue) throw Unsupported("paperSize", sheetName);
            if (copies is 0U or > 32_767U) throw Unsupported("copies", sheetName);
            if (firstPage > 32_767U) throw Unsupported("firstPageNumber", sheetName);
            int flags = element.Attribute("orientation") switch {
                null or "default" => 0x0008,
                "portrait" => 0,
                "landscape" => 0x0001,
                _ => throw Unsupported("orientation", sheetName)
            };
            if (XlsbWorkbookMarkup.ReadBoolean(element, "blackAndWhite") == true) flags |= 0x0004;
            if (XlsbWorkbookMarkup.ReadBoolean(element, "useFirstPageNumber") == true) flags |= 0x0010;
            if (XlsbWorkbookMarkup.ReadBoolean(element, "draft") == true) flags |= 0x0020;
            XlsbPayloadWriter.WriteUInt32(payload, paper);
            XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadUInt32(element, "horizontalDpi") ?? 600U);
            XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadUInt32(element, "verticalDpi") ?? 600U);
            XlsbPayloadWriter.WriteUInt32(payload, copies);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)firstPage);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)flags);
            XlsbPayloadWriter.WriteNullableWideString(payload, printerSettingsId);
        }

        private static void CheckAttributes(OfficeXmlNode element, string sheetName, params string[] allowed) {
            if (element.Exists && XlsbWorkbookMarkup.UnsupportedAttribute(element, allowed) is string name) throw Unsupported(name, sheetName);
        }

        private static NotSupportedException Unsupported(string setting, string sheetName) =>
            new($"Native XLSB saving cannot write the setting '{setting}' of chart sheet '{sheetName}'.");
    }
}
