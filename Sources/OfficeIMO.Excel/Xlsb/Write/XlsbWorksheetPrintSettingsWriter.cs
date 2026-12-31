using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes standard worksheet print options and page margins.</summary>
    internal static class XlsbWorksheetPrintSettingsWriter {
        private const int BrtMargins = 476;
        private const int BrtPrintOptions = 477;
        private const int BrtPageSetup = 478;
        private const int BrtBeginHeaderFooter = 479;
        private const int BrtEndHeaderFooter = 480;

        private static readonly string[] HeaderNames = {
            "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"
        };

        private static readonly string[] PageSetupAttributes = {
            "paperSize", "scale", "firstPageNumber", "fitToWidth", "fitToHeight", "pageOrder", "orientation", "usePrinterDefaults",
            "blackAndWhite", "draft", "cellComments", "useFirstPageNumber", "errors", "horizontalDpi", "verticalDpi", "copies"
        };

        internal static void Write(Stream output, OfficeXmlNode worksheet, string sheetName, string? printerSettingsId = null) {
            ArgumentNullException.ThrowIfNull(output);
            foreach ((string name, _, _) in Elements) {
                foreach (XlsbGeneratedRecord record in CreateRecords(worksheet, name, sheetName, printerSettingsId)) {
                    XlsbRecordWriter.Write(output, record.Type, record.Payload);
                }
            }
        }

        /// <summary>The print settings in record order, with the records that open and close each of them.</summary>
        internal static readonly (string Name, int Begin, int End)[] Elements = {
            (XlsbWorksheetPrintSettingsProjector.Options, BrtPrintOptions, BrtPrintOptions),
            (XlsbWorksheetPrintSettingsProjector.Margins, BrtMargins, BrtMargins),
            (XlsbWorksheetPrintSettingsProjector.Setup, BrtPageSetup, BrtPageSetup),
            (XlsbWorksheetPrintSettingsProjector.Headers, BrtBeginHeaderFooter, BrtEndHeaderFooter)
        };

        /// <summary>The records of one kind of print setting, or none when the worksheet lacks it.</summary>
        internal static XlsbGeneratedRecord[] CreateRecords(OfficeXmlNode worksheet, string name, string sheetName, string? printerSettingsId) {
            OfficeXmlNode element = XlsbWorksheetMarkup.Child(worksheet, name);
            if (element.IsNone) return Array.Empty<XlsbGeneratedRecord>();
            return name switch {
                XlsbWorksheetPrintSettingsProjector.Options => new[] { new XlsbGeneratedRecord(BrtPrintOptions, CreatePrintOptionsPayload(element, sheetName)) },
                XlsbWorksheetPrintSettingsProjector.Margins => new[] { new XlsbGeneratedRecord(BrtMargins, CreateMarginsPayload(element, sheetName)) },
                XlsbWorksheetPrintSettingsProjector.Setup => new[] { new XlsbGeneratedRecord(BrtPageSetup, CreatePageSetupPayload(element, sheetName, printerSettingsId)) },
                _ => new[] {
                    new XlsbGeneratedRecord(BrtBeginHeaderFooter, CreateHeaderFooterPayload(element, sheetName)),
                    new XlsbGeneratedRecord(BrtEndHeaderFooter, Array.Empty<byte>())
                }
            };
        }

        private static byte[] CreatePrintOptionsPayload(OfficeXmlNode options, string sheetName) {
            if (options.FirstChild.Exists) {
                throw new NotSupportedException($"Native XLSB generation does not support child content in print options on worksheet '{sheetName}'.");
            }
            EnsureOnlyAttributes(options, sheetName, "horizontalCentered", "verticalCentered", "headings", "gridLines", "gridLinesSet");
            ushort flags = (ushort)((XlsbWorkbookMarkup.ReadBoolean(options, "horizontalCentered") == true ? 0x0001 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(options, "verticalCentered") == true ? 0x0002 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(options, "headings") == true ? 0x0004 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(options, "gridLines") == true ? 0x0008 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(options, "gridLinesSet") == false ? 0 : 0x0010));
            return new[] { (byte)flags, (byte)(flags >> 8) };
        }

        private static byte[] CreateMarginsPayload(OfficeXmlNode margins, string sheetName) {
            if (margins.FirstChild.Exists) {
                throw new NotSupportedException($"Native XLSB generation does not support child content in page margins on worksheet '{sheetName}'.");
            }
            EnsureOnlyAttributes(margins, sheetName, "left", "right", "top", "bottom", "header", "footer");
            double[] values = {
                RequireMargin(margins, "left", sheetName),
                RequireMargin(margins, "right", sheetName),
                RequireMargin(margins, "top", sheetName),
                RequireMargin(margins, "bottom", sheetName),
                RequireMargin(margins, "header", sheetName),
                RequireMargin(margins, "footer", sheetName)
            };
            using var output = new MemoryStream(48);
            foreach (double value in values) {
                XlsbPayloadWriter.WriteDouble(output, value);
            }
            return output.ToArray();
        }

        private static byte[] CreatePageSetupPayload(OfficeXmlNode pageSetup, string sheetName, string? printerSettingsId) {
            if (pageSetup.FirstChild.Exists) {
                throw new NotSupportedException($"Native XLSB generation does not support child content in page setup on worksheet '{sheetName}'.");
            }
            string? unsupported = null;
            foreach (OfficeXmlAttribute attribute in pageSetup.Attributes()) {
                // XlsbWorksheetPrinterSettings settles what the relationship id refers to.
                if (XlsbEditorMarkup.IsIgnorable(attribute) || attribute.LocalName == "id" && pageSetup.HasAttribute(OfficeXmlNamespaces.Relationships, "id")) continue;
                if (attribute.NamespaceUri.Length != 0 || Array.IndexOf(PageSetupAttributes, attribute.LocalName) < 0) unsupported ??= attribute.LocalName;
            }
            if (unsupported != null) throw UnsupportedAttribute(unsupported, sheetName);
            // The record has no way to leave a value out, and 0 means something else, such as an automatic number of pages.
            uint scale = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "scale") ?? 100U;
            uint copies = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "copies") ?? 1U;
            uint firstPageNumber = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "firstPageNumber") ?? 1U;
            uint fitToWidth = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "fitToWidth") ?? 1U;
            uint fitToHeight = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "fitToHeight") ?? 1U;
            uint paperSize = XlsbWorkbookMarkup.ReadUInt32(pageSetup, "paperSize") ?? 1U;
            if (paperSize >= int.MaxValue
                || (paperSize >= 119U && paperSize <= 256U)
                || (scale != 0U && (scale < 10U || scale > 400U))
                || copies > 32_767U
                || firstPageNumber > 32_767U
                || fitToWidth > 32_767U
                || fitToHeight > 32_767U) {
                throw new NotSupportedException($"Native XLSB generation cannot encode one or more out-of-range page-setup values on worksheet '{sheetName}'.");
            }

            string pageOrder = pageSetup.Attribute("pageOrder") ?? "downThenOver";
            string orientation = pageSetup.Attribute("orientation") ?? "default";
            string comments = pageSetup.Attribute("cellComments") ?? "none";
            string errors = pageSetup.Attribute("errors") ?? "displayed";
            if (pageOrder is not ("downThenOver" or "overThenDown")
                || orientation is not ("default" or "portrait" or "landscape")
                || comments is not ("none" or "asDisplayed" or "atEnd")
                || errors is not ("displayed" or "blank" or "dash" or "NA")) {
                throw new NotSupportedException($"Native XLSB generation cannot encode one or more unknown page-setup enum values on worksheet '{sheetName}'.");
            }
            ushort flags = 0;
            if (pageOrder == "overThenDown") flags |= 0x0001;
            if (orientation == "landscape") flags |= 0x0002;
            if (XlsbWorkbookMarkup.ReadBoolean(pageSetup, "blackAndWhite") == true) flags |= 0x0008;
            if (XlsbWorkbookMarkup.ReadBoolean(pageSetup, "draft") == true) flags |= 0x0010;
            if (comments != "none") flags |= 0x0020;
            if (orientation == "default") flags |= 0x0040;
            if (XlsbWorkbookMarkup.ReadBoolean(pageSetup, "useFirstPageNumber") == true) flags |= 0x0080;
            if (comments == "atEnd") flags |= 0x0100;
            if (errors == "blank") flags |= 0x0200;
            else if (errors == "dash") flags |= 0x0400;
            else if (errors == "NA") flags |= 0x0600;

            using var output = new MemoryStream(38);
            XlsbPayloadWriter.WriteUInt32(output, paperSize);
            XlsbPayloadWriter.WriteUInt32(output, scale);
            XlsbPayloadWriter.WriteUInt32(output, XlsbWorkbookMarkup.ReadUInt32(pageSetup, "horizontalDpi") ?? 600U);
            XlsbPayloadWriter.WriteUInt32(output, XlsbWorkbookMarkup.ReadUInt32(pageSetup, "verticalDpi") ?? 600U);
            XlsbPayloadWriter.WriteUInt32(output, copies);
            XlsbPayloadWriter.WriteUInt32(output, firstPageNumber);
            XlsbPayloadWriter.WriteUInt32(output, fitToWidth);
            XlsbPayloadWriter.WriteUInt32(output, fitToHeight);
            XlsbPayloadWriter.WriteUInt16(output, flags);
            XlsbPayloadWriter.WriteNullableWideString(output, printerSettingsId);
            return output.ToArray();
        }

        private static byte[] CreateHeaderFooterPayload(OfficeXmlNode headerFooter, string sheetName) {
            EnsureOnlyAttributes(headerFooter, sheetName, "differentOddEven", "differentFirst", "scaleWithDoc", "alignWithMargins");
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode child in headerFooter.Children()) {
                if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML || Array.IndexOf(HeaderNames, child.LocalName) < 0 || child.FirstChild.Exists) {
                    throw new NotSupportedException($"Native XLSB generation does not support header/footer content '{child.LocalName}' on worksheet '{sheetName}'.");
                }
                if (!seen.Add(child.LocalName)) {
                    throw new NotSupportedException($"Native XLSB generation requires at most one '{child.LocalName}' element on worksheet '{sheetName}'.");
                }
                EnsureOnlyAttributes(child, sheetName);
            }

            ushort flags = (ushort)((XlsbWorkbookMarkup.ReadBoolean(headerFooter, "differentOddEven") == true ? 0x0001 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(headerFooter, "differentFirst") == true ? 0x0002 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(headerFooter, "scaleWithDoc") != false ? 0x0004 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(headerFooter, "alignWithMargins") != false ? 0x0008 : 0));
            using var output = new MemoryStream();
            XlsbPayloadWriter.WriteUInt16(output, flags);
            foreach (string name in HeaderNames) {
                WriteNullableWideString(output, headerFooter.ChildText(OfficeXmlNamespaces.SpreadsheetML, name), sheetName);
            }
            return output.ToArray();
        }

        private static double RequireMargin(OfficeXmlNode margins, string detail, string sheetName) {
            string? attribute = margins.Attribute(detail);
            if (attribute == null) throw MarginRequired(detail, sheetName);
            double value = System.Xml.XmlConvert.ToDouble(attribute);
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D || value >= 49D) {
                throw MarginRequired(detail, sheetName);
            }
            return value;
        }

        private static NotSupportedException MarginRequired(string detail, string sheetName) =>
            new($"Native XLSB generation requires a {detail} page margin from 0 up to 49 inches on worksheet '{sheetName}'.");

        private static void WriteNullableWideString(Stream output, string? value, string sheetName) {
            if (value == null) {
                XlsbPayloadWriter.WriteUInt32(output, uint.MaxValue);
                return;
            }
            if (value.Length > 255) {
                throw new NotSupportedException($"Native XLSB generation limits each header/footer string to 255 characters on worksheet '{sheetName}'.");
            }
            XlsbPayloadWriter.WriteUInt32(output, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void EnsureOnlyAttributes(OfficeXmlNode element, string sheetName, params string[] allowedNames) {
            string? unsupported = XlsbWorkbookMarkup.UnsupportedAttribute(element, allowedNames);
            if (unsupported != null) {
                throw UnsupportedAttribute(unsupported, sheetName);
            }
        }

        private static NotSupportedException UnsupportedAttribute(string name, string sheetName) =>
            new($"Native XLSB generation does not yet support print-setting attribute '{name}' on worksheet '{sheetName}'.");
    }
}
