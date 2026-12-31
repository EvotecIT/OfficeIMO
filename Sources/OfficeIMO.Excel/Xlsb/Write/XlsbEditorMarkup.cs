using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// SpreadsheetML that an application stores for itself: version stamps, co-authoring ids, cached text descents and the
    /// folder a workbook was last saved in. It says nothing about the content, and an application writes its own again on the
    /// next save, so a native XLSB file leaves it out without reporting a loss.
    /// </summary>
    internal static class XlsbEditorMarkup {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private const string RevisionPrefix = "http://schemas.microsoft.com/office/spreadsheetml/";
        private const string AlternateContentPreferences = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

        internal static bool IsIgnorable(OfficeXmlAttribute attribute) {
            if (attribute.NamespaceUri.Length == 0) return false;
            // The prefixes named by Ignorable matter only to content, which is checked where it occurs.
            if (attribute.NamespaceUri == MarkupCompatibility) return attribute.LocalName == "Ignorable";
            if (attribute.NamespaceUri == AlternateContentPreferences) return attribute.LocalName is "dyDescent" or "knownFonts";
            return attribute.LocalName == "uid" && attribute.NamespaceUri.StartsWith(RevisionPrefix, StringComparison.Ordinal)
                && attribute.NamespaceUri.IndexOf("/revision", StringComparison.Ordinal) > 0;
        }

        /// <summary>
        /// Whether a workbook child holds only version, revision, saved-path or calculation-engine stamps, or names the slicer
        /// and timeline caches that <see cref="XlsbFilterControlTable"/> writes or reports.
        /// </summary>
        internal static bool IsIgnorableWorkbookChild(OfficeXmlNode child) {
            if (child.Is(Spreadsheet, "fileVersion")) return true;
            if (child.LocalName == "revisionPtr" && child.NamespaceUri.StartsWith(RevisionPrefix, StringComparison.Ordinal)) return true;
            if (child.LocalName == "AlternateContent" && child.NamespaceUri == MarkupCompatibility) {
                return HasOnly(child, static choice => choice.NamespaceUri == MarkupCompatibility
                    && HasOnly(choice, static item => item.LocalName == "absPath" && item.FirstChild.IsNone));
            }
            return child.Is(Spreadsheet, "extLst") && HasOnly(child, static extension => extension.Is(Spreadsheet, "ext")
                && (Biff12.XlsbFilterControlKind.IsList(extension, Biff12.XlsbFilterControlKind.Workbook) || HasOnly(extension, static item => IsEngineStamp(item))));
        }

        /// <summary>Whether a stylesheet extension only names the built-in default slicer or timeline style.</summary>
        internal static bool IsIgnorableStyleExtension(OfficeXmlNode extension) =>
            HasOnly(extension, static item => item.FirstChild.IsNone && item.LocalName switch {
                "slicerStyles" => item.Attribute("defaultSlicerStyle") is null or "SlicerStyleLight1",
                "timelineStyles" => item.Attribute("defaultTimelineStyle") is null or "TimeSlicerStyleLight1",
                _ => false
            });

        // calcFeatures lists what the calculation engine knew about, version the compatibility version it calculated with, and
        // the 2013 workbookPr only holds chartTrackingRefBase. The 2010 one is empty unless a workbook default was changed.
        // XlsbCompatibilityVersionCodec keeps the compatibility version.
        private static bool IsEngineStamp(OfficeXmlNode item) => item.LocalName switch {
            "calcFeatures" => true,
            "version" => item.FirstChild.IsNone,
            "workbookPr" => item.FirstChild.IsNone && item.Attributes().All(static attribute => attribute.LocalName == "chartTrackingRefBase"),
            _ => false
        };

        private static bool HasOnly(OfficeXmlNode parent, Func<OfficeXmlNode, bool> expected) {
            if (parent.FirstChild.IsNone) return false;
            foreach (OfficeXmlNode child in parent.Children()) if (!expected(child)) return false;
            return true;
        }
    }
}
