using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Maps CT_WorkbookPr to the BrtWbProp record and back.</summary>
    internal static class XlsbWorkbookProperties {
        internal const string ElementName = "workbookPr";
        private const uint NoSavedLinkValues = 1U << 7;
        private const uint Date1904 = 1U;

        // Attribute, its flag, whether the set flag means false, and the value an absent attribute has.
        private static readonly (string Name, uint Flag, bool Inverted, bool Default)[] Switches = {
            ("showBorderUnselectedTables", 1U << 2, true, true),
            ("filterPrivacy", 1U << 3, false, false),
            ("promptedSolutions", 1U << 4, false, false),
            ("backupFile", 1U << 6, false, false),
            ("saveExternalLinkValues", NoSavedLinkValues, true, true),
            ("hidePivotFieldList", 1U << 10, false, false),
            ("publishItems", 1U << 11, false, false),
            ("checkCompatibility", 1U << 12, false, false),
            ("showPivotChartFilter", 1U << 15, false, false),
            ("refreshAllConnections", 1U << 18, false, false),
        };

        // Preferences for later editing in Excel. They are written, but older native files leave the bits unset without
        // meaning anything by it, so reading doesn't turn them into workbook settings.
        private static readonly (string Name, uint Flag)[] WriteOnlySwitches = {
            ("showInkAnnotation", 1U << 5), ("autoCompressPictures", 1U << 16)
        };

        private static readonly string[] LinkUpdates = { "userSet", "never", "always" };
        private static readonly string[] Objects = { "all", "placeholders", "none" };

        /// <summary>The workbook settings the record cannot hold, one message each; every other setting is written.</summary>
        internal static IEnumerable<string> FindUnsupported(OfficeXmlNode properties) {
            foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
                if (XlsbEditorMarkup.IsIgnorable(attribute)) continue;
                string name = attribute.LocalName;
                bool supported = attribute.NamespaceUri.Length == 0 && name switch {
                    "date1904" or "codeName" or "defaultThemeVersion" or "showInkAnnotation" or "autoCompressPictures" => true,
                    "updateLinks" => Array.IndexOf(LinkUpdates, attribute.Value) >= 0,
                    "showObjects" => Array.IndexOf(Objects, attribute.Value) >= 0,
                    // Only ISO strict workbooks turn 1900 date compatibility off; the record has no field for it.
                    "dateCompatibility" => attribute.Value is "1" or "true",
                    "allowRefreshQuery" => attribute.Value is "0" or "false",
                    _ => Switches.Any(item => item.Name == name)
                };
                if (!supported) yield return $"Native XLSB generation does not yet support workbook property '{name}' with value '{attribute.Value}'.";
            }
            if (properties.FirstChild.Exists) yield return "Native XLSB generation does not yet support workbook property extensions.";
        }

        internal static byte[] CreatePayload(OfficeXmlNode properties, bool uses1904DateSystem) {
            uint flags = uses1904DateSystem ? Date1904 : 0U;
            foreach (var item in Switches) {
                if ((ReadSwitch(properties, item.Name) ?? item.Default) != item.Inverted) flags |= item.Flag;
            }
            foreach (var item in WriteOnlySwitches) {
                if (ReadSwitch(properties, item.Name) ?? true) flags |= item.Flag;
            }
            flags |= (uint)Math.Max(0, Array.IndexOf(LinkUpdates, properties.Attribute("updateLinks"))) << 8;
            flags |= (uint)Math.Max(0, Array.IndexOf(Objects, properties.Attribute("showObjects"))) << 13;
            using var payload = new MemoryStream(32);
            XlsbPayloadWriter.WriteUInt32(payload, flags);
            XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadUInt32(properties, "defaultThemeVersion") ?? 0U);
            XlsbPayloadWriter.WriteWideString(payload, properties.Attribute("codeName") ?? string.Empty);
            return payload.ToArray();
        }

        /// <summary>Writes the settings the workbook states; a workbook with only default settings gets no element.</summary>
        internal static void Apply(OfficeXmlNode workbook, XlsbWorkbook source) {
            var attributes = Attributes(source).ToList();
            if (attributes.Count == 0) return;
            OfficeXmlNode properties = XlsbWorkbookMarkup.Child(workbook, ElementName);
            if (properties.IsNone) properties = XlsbWorkbookMarkup.Add(workbook, ElementName);
            foreach (var attribute in attributes) properties.SetAttribute(attribute.Key, attribute.Value);
        }

        /// <summary>Whether a loaded workbook still has the settings it was read with, apart from the date system and the theme version, which are written.</summary>
        internal static bool Matches(OfficeXmlNode properties, XlsbWorkbook source) {
            if (properties.FirstChild.Exists) return false;
            var expected = Attributes(source).Where(static item => item.Key is not ("date1904" or "defaultThemeVersion")).ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
            int matched = 0;
            foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
                if (attribute.NamespaceUri.Length != 0) return false;
                if (attribute.LocalName is "date1904" or "defaultThemeVersion") continue;
                if (!expected.TryGetValue(attribute.LocalName, out string? value) || value != attribute.Value) return false;
                matched++;
            }
            return matched == expected.Count;
        }

        private static IEnumerable<KeyValuePair<string, string>> Attributes(XlsbWorkbook source) {
            if (source.Uses1904DateSystem) yield return Pair("date1904", "1");
            uint flags = source.PropertyFlags;
            uint objects = flags >> 13 & 3U;
            if (objects != 0U && objects < Objects.Length) yield return Pair("showObjects", Objects[objects]);
            uint links = flags >> 8 & 3U;
            foreach (var item in Switches) {
                bool value = (flags & item.Flag) != 0 != item.Inverted;
                if (value != item.Default) yield return Pair(item.Name, value ? "1" : "0");
            }
            if (!string.IsNullOrEmpty(source.CodeName)) yield return Pair("codeName", source.CodeName!);
            if (links != 0U && links < LinkUpdates.Length) yield return Pair("updateLinks", LinkUpdates[links]);
            if (source.DefaultThemeVersion != 0U) {
                yield return Pair("defaultThemeVersion", source.DefaultThemeVersion.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        private static KeyValuePair<string, string> Pair(string name, string value) => new(name, value);

        private static bool? ReadSwitch(OfficeXmlNode properties, string name) =>
            properties.Exists ? XlsbWorkbookMarkup.ReadBoolean(properties, name) : null;
    }
}
