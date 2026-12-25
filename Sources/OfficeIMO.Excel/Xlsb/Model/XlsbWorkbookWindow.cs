using System.Globalization;

namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>The position, size and parts of the first workbook window (BrtBookView, MS-XLSB 2.4.310), apart from its tabs.</summary>
    internal sealed class XlsbWorkbookWindow {
        internal const uint DefaultWidth = 28_800U;
        internal const uint DefaultHeight = 17_640U;
        internal const uint DefaultTabRatio = 600U;
        private readonly List<(string Name, string Value)> _attributes = new List<(string, string)>();

        internal XlsbWorkbookWindow(byte[] payload) {
            void Add(string name, long value, long defaultValue) {
                if (value != defaultValue) _attributes.Add((name, value.ToString(CultureInfo.InvariantCulture)));
            }
            byte flags = payload[28];
            if ((flags & 0x02) != 0) _attributes.Add(("visibility", "veryHidden"));
            else if ((flags & 0x01) != 0) _attributes.Add(("visibility", "hidden"));
            Add("minimized", (flags >> 2) & 1, 0);
            Add("showHorizontalScroll", (flags >> 3) & 1, 1);
            Add("showVerticalScroll", (flags >> 4) & 1, 1);
            Add("showSheetTabs", (flags >> 5) & 1, 1);
            Add("xWindow", BitConverter.ToInt32(payload, 0), 0);
            Add("yWindow", BitConverter.ToInt32(payload, 4), 0);
            Add("windowWidth", BitConverter.ToUInt32(payload, 8), DefaultWidth);
            Add("windowHeight", BitConverter.ToUInt32(payload, 12), DefaultHeight);
            Add("tabRatio", BitConverter.ToUInt32(payload, 16), DefaultTabRatio);
            Add("autoFilterDateGrouping", (flags >> 6) & 1, 1);
        }

        /// <summary>Whether the window differs from the one a workbook without window settings gets.</summary>
        internal bool HasSettings => _attributes.Count != 0;

        internal void Apply(OfficeXmlNode view) {
            foreach ((string name, string value) in _attributes) view.SetAttribute(name, value);
        }

        /// <summary>Whether <paramref name="view"/> still holds these settings; its active and first tab are not compared.</summary>
        internal bool Matches(OfficeXmlNode view) {
            int found = 0;
            foreach (OfficeXmlAttribute attribute in view.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && attribute.LocalName is "activeTab" or "firstSheet") continue;
                if (attribute.NamespaceUri.Length != 0 || !_attributes.Contains((attribute.LocalName, attribute.Value))) return false;
                found++;
            }
            return found == _attributes.Count;
        }
    }
}
