using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelChart {
        private static OfficeXmlNode NewDataPoint(OfficeXmlNode series) => series.CreateElement(ExcelChartXml.C, "dPt");

        private static OfficeXmlNode NewDataLabels(OfficeXmlNode parent) => parent.CreateElement(ExcelChartXml.C, "dLbls");

        /// <summary>An ARGB literal as a colour, through <see cref="ExcelColor"/>.</summary>
        private static OfficeColor? ColorFromArgb(string argb) => ExcelColor.FromSpreadsheetColor(null, null, null, argb);

        /// <summary>The workbook theme's value for a <c>a:solidFill</c>, as worksheet colours resolve.</summary>
        private static string? ResolveImageExportSolidFill(OfficeXmlNode solidFill, ExcelPartRef workbookPart) =>
            OfficeOpenXmlThemeColorResolver.ResolveColor(solidFill,
                ExcelThemeColorResolver.FindColorScheme(workbookPart.IsNone ? default : workbookPart.Theme.Root))?.ToArgbHex();

        /// <summary>The axis line the image export draws: only one an axis line call set in this session.</summary>
        private static OfficeXmlNode ImageExportAxisShapeProperties(OfficeXmlNode axis) =>
            AxisShapePropertiesQuirk.AuthoredShapeProperties(axis);

        /// <summary>
        /// Earlier versions kept an axis line set in memory apart from the <c>c:spPr</c> the axis was loaded with: a later
        /// axis line call edits the one it made, a new one goes next to a loaded one, and the image export draws only the
        /// one made in memory. The table records which <c>c:spPr</c> an axis line call made, so output stays the same.
        /// </summary>
        private static class AxisShapePropertiesQuirk {
            private static readonly ExcelNodeTable<object> Authored = new();

            /// <summary>The axis' <c>c:spPr</c> made by an axis line call, or none.</summary>
            internal static OfficeXmlNode AuthoredShapeProperties(OfficeXmlNode axis) {
                foreach (OfficeXmlNode properties in axis.Children(ExcelChartXml.C, "spPr")) {
                    if (Authored.Contains(properties)) return properties;
                }
                return OfficeXmlNode.None;
            }

            /// <summary>The axis' first <c>c:spPr</c> that no axis line call made, or none.</summary>
            internal static OfficeXmlNode ChartShapeProperties(OfficeXmlNode axis) {
                foreach (OfficeXmlNode properties in axis.Children(ExcelChartXml.C, "spPr")) {
                    if (!Authored.Contains(properties)) return properties;
                }
                return OfficeXmlNode.None;
            }

            /// <summary>An axis <c>c:extLst</c> the axis code inserts before; earlier versions never found a loaded one.</summary>
            internal static OfficeXmlNode GenericExtensionList(OfficeXmlNode axis) => OfficeXmlNode.None;

            /// <summary>A new, detached <c>c:spPr</c> for an axis line.</summary>
            internal static OfficeXmlNode NewAuthoredShapeProperties(OfficeXmlNode axis) {
                OfficeXmlNode properties = axis.CreateElement(ExcelChartXml.C, "spPr");
                Authored.Set(properties, Authored);
                return properties;
            }

            /// <summary>Inserts the axis line's <c>c:spPr</c> before the reference, or last.</summary>
            internal static void InsertAuthoredShapeProperties(OfficeXmlNode axis, OfficeXmlNode properties, OfficeXmlNode insertBefore) =>
                axis.InsertBefore(properties, insertBefore);
        }
    }

    public partial class ExcelDocument {
        // The text a plain number would be stored as in its cell; false when the value does not store as a number.
        private bool TryCoerceNumberCellText(object value, out string? text) {
            var (cellValue, cellType) = CoerceValueHelper.Coerce(value, static shared => shared, dateSystem: DateSystem);
            text = cellType == ExcelCellValueType.Number ? cellValue : null;
            return cellType == ExcelCellValueType.Number;
        }

        /// <summary>
        /// Creates the SpreadsheetML worksheet child <paramref name="localName"/> in the worksheet's tree, read with its
        /// content from <paramref name="xml"/>.
        /// </summary>
        private static OfficeXmlNode CreateWorksheetMetadataElement(OfficeXmlNode worksheet, string localName, string xml) {
            OfficeXmlTree tree = worksheet.Tree ?? throw new InvalidOperationException("There is no worksheet to create the element in.");
            byte[] bytes = Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree fragment = OfficeXmlTree.Parse(bytes, bytes.Length, tree.Namespaces);
            var root = new OfficeXmlNode(fragment, fragment.Root);
            if (!root.Is(OfficeXmlNamespaces.SpreadsheetML, localName))
                throw new ArgumentException("The markup is not a SpreadsheetML " + localName + " element.", nameof(xml));
            return new OfficeXmlNode(tree, tree.ImportElement(fragment, fragment.Root));
        }

        /// <summary>Sets an attribute under the prefix it was read with.</summary>
        private static void SetMarkupAttribute(OfficeXmlNode element, string prefix, string localName, string namespaceUri, string value) {
            if (namespaceUri.Length == 0) {
                element.SetAttribute(localName, value);
                return;
            }
            OfficeXmlTree tree = element.Tree ?? throw new InvalidOperationException("There is no element to set the attribute on.");
            tree.SetAttribute(element.Node, namespaceUri, localName, value, prefix);
        }
    }

    public partial class ExcelSheet {
        private static OfficeXmlNode NewChartExReference(OfficeXmlNode context, string relationshipId) {
            OfficeXmlNode reference = context.CreateElement(ExcelChartXml.ChartExUri, "chart", "cx");
            reference.SetAttribute(ExcelChartXml.R, "id", relationshipId);
            return reference;
        }

        private static OfficeXmlNode NewSvgBlip(OfficeXmlNode context, string? relationshipId) {
            OfficeXmlNode blip = context.CreateElement("http://schemas.microsoft.com/office/drawing/2016/SVG/main", "svgBlip", "asvg");
            blip.SetAttribute(ExcelChartXml.R, "embed", relationshipId);
            return blip;
        }

        private const string ConditionalX14Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string ConditionalExcelNamespace = "http://schemas.microsoft.com/office/excel/2006/main";

        private static readonly HashSet<string> ConditionalRuleAttributes = new(StringComparer.Ordinal) {
            "type", "dxfId", "priority", "stopIfTrue", "aboveAverage", "percent", "bottom", "operator", "text", "timePeriod",
            "rank", "stdDev", "equalAverage", "activePresent", "id"
        };

        private static readonly HashSet<string> ConditionalMainElements = new(StringComparer.Ordinal) {
            "conditionalFormatting", "cfRule", "formula", "colorScale", "dataBar", "iconSet", "cfvo", "color", "extLst", "ext"
        };

        private static readonly HashSet<string> ConditionalX14Elements = new(StringComparer.Ordinal) {
            "conditionalFormatting", "cfRule", "colorScale", "dataBar", "iconSet", "cfvo", "cfIcon", "color", "fillColor",
            "borderColor", "negativeFillColor", "negativeBorderColor", "axisColor", "dxf", "id"
        };

        /// <summary>
        /// Whether a conditional formatting container or rule carries an attribute its schema doesn't define, which the
        /// typed projection would drop.
        /// </summary>
        private static bool HasUnknownConditionalAttributes(OfficeXmlNode node) {
            foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                if (attribute.NamespaceUri.Length != 0) return true;
                bool known = node.LocalName switch {
                    "conditionalFormatting" => attribute.LocalName is "pivot" || attribute.LocalName == "sqref" && node.NamespaceId == OfficeXmlNamespaces.SpreadsheetML,
                    "cfRule" => ConditionalRuleAttributes.Contains(attribute.LocalName)
                        && (attribute.LocalName is not ("activePresent" or "id") || node.NamespaceUri == ConditionalX14Namespace),
                    _ => true
                };
                if (!known) return true;
            }
            return false;
        }

        /// <summary>
        /// Whether an element under a conditional formatting rule is outside the conditional formatting schema. The
        /// differential format of an Office 2010 rule is style markup and counts as known with its content.
        /// </summary>
        private static bool IsUnknownConditionalMarkup(OfficeXmlNode node) {
            if (node.NamespaceId == OfficeXmlNamespaces.SpreadsheetML) {
                return !ConditionalMainElements.Contains(node.LocalName) && !IsInsideConditionalDifferentialFormat(node);
            }
            string uri = node.NamespaceUri;
            if (uri == ConditionalX14Namespace) return !ConditionalX14Elements.Contains(node.LocalName);
            if (uri == ConditionalExcelNamespace) return node.LocalName is not ("f" or "sqref");
            return true;
        }

        private static bool IsInsideConditionalDifferentialFormat(OfficeXmlNode node) {
            for (OfficeXmlNode parent = node.Parent; parent.Exists; parent = parent.Parent) {
                if (parent.LocalName == "dxf" && parent.NamespaceUri == ConditionalX14Namespace) return true;
            }
            return false;
        }
    }
}
