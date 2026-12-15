using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTable {

        /// <summary>
        ///     Applies a style preset to the table.
        /// </summary>
#pragma warning disable RS0026 // A preset and a style name are different inputs; calls stay unambiguous.
        public PowerPointTable ApplyStyle(PowerPointTableStylePreset preset) {
#pragma warning restore RS0026
            if (!string.IsNullOrWhiteSpace(preset.StyleId)) {
                StyleId = preset.StyleId;
            }
            if (preset.FirstRow.HasValue) {
                FirstRow = preset.FirstRow.Value;
            }
            if (preset.LastRow.HasValue) {
                LastRow = preset.LastRow.Value;
            }
            if (preset.FirstColumn.HasValue) {
                FirstColumn = preset.FirstColumn.Value;
            }
            if (preset.LastColumn.HasValue) {
                LastColumn = preset.LastColumn.Value;
            }
            if (preset.BandedRows.HasValue) {
                BandedRows = preset.BandedRows.Value;
            }
            if (preset.BandedColumns.HasValue) {
                BandedColumns = preset.BandedColumns.Value;
            }
            return this;
        }

        /// <summary>
        ///     Applies a table style by its name or style id, matched without regard to case, with optional banding and
        ///     heading toggles.
        /// </summary>
        /// <exception cref="InvalidOperationException">The presentation has no table style with that name or id.</exception>
#pragma warning disable RS0026 // A preset and a style name are different inputs; calls stay unambiguous.
        public PowerPointTable ApplyStyle(string nameOrId,
#pragma warning restore RS0026
            bool? firstRow = null, bool? lastRow = null, bool? firstColumn = null, bool? lastColumn = null,
            bool? bandedRows = null, bool? bandedColumns = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(nameOrId);

            string? styleId = ResolveStyleId(nameOrId, ignoreCase: true);
            if (string.IsNullOrWhiteSpace(styleId)) {
                throw new InvalidOperationException($"Table style '{nameOrId}' was not found in the presentation.");
            }

            StyleId = styleId;
            if (firstRow.HasValue) {
                FirstRow = firstRow.Value;
            }
            if (lastRow.HasValue) {
                LastRow = lastRow.Value;
            }
            if (firstColumn.HasValue) {
                FirstColumn = firstColumn.Value;
            }
            if (lastColumn.HasValue) {
                LastColumn = lastColumn.Value;
            }
            if (bandedRows.HasValue) {
                BandedRows = bandedRows.Value;
            }
            if (bandedColumns.HasValue) {
                BandedColumns = bandedColumns.Value;
            }
            return this;
        }

        private string? ResolveStyleId(string styleName, bool ignoreCase) {
            StringComparison comparison = ignoreCase
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal;

            // A table on a slide reads the presentation's table styles, which are added with the built-in styles first
            // when the presentation has none.
            PowerPointPartRef slide = SlidePartRef;
            PowerPointPartRef styles = !slide.IsNone && slide.Document is { } document ? document.EnsureTableStylesPart() : default;
            foreach (OfficeXmlNode style in styles.Root.Children(D, "tblStyle")) {
                string? styleId = style.Attribute("styleId");
                if (!string.IsNullOrWhiteSpace(styleId) && string.Equals(styleId, styleName, comparison)) {
                    return styleId;
                }

                string? name = style.Attribute("styleName");
                if (!string.IsNullOrWhiteSpace(name) && string.Equals(name, styleName, comparison)) {
                    return styleId;
                }
            }

            using Stream? resource = typeof(PowerPointTable).Assembly
                .GetManifestResourceStream("OfficeIMO.PowerPoint.Resources.tableStyles.xml");
            if (resource != null) {
                return ResolveStyleIdFromXml(styleName, comparison, resource);
            }

            return null;
        }

        private static string? ResolveStyleIdFromXml(string styleName, StringComparison comparison, Stream stream) {
            XDocument document = PowerPointXmlReader.LoadPackagePartXml(stream);
            XElement? root = document.Root;
            if (root == null) {
                return null;
            }

            XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
            foreach (XElement style in root.Elements(drawing + "tblStyle")) {
                string? styleId = style.Attribute("styleId")?.Value;
                if (!string.IsNullOrWhiteSpace(styleId) && string.Equals(styleId, styleName, comparison)) {
                    return styleId;
                }

                string? name = style.Attribute("styleName")?.Value;
                if (!string.IsNullOrWhiteSpace(name) && string.Equals(name, styleName, comparison)) {
                    return styleId;
                }
            }

            return null;
        }
    }
}
