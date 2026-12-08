using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Maps the documented HTML rich-text subset without interpreting markup as executable content.</summary>
internal static class SpreadsheetXmlRichText {
    internal static readonly XNamespace Html = "http://www.w3.org/TR/REC-html40";
    private static readonly string[] Tags = { "B", "I", "U", "S", "Sub", "Sup", "Font" };

    internal static IReadOnlyList<ExcelRichTextRun> Read(XElement source, SpreadsheetXmlContext context) {
        var result = new List<ExcelRichTextRun>();
        foreach (XNode node in source.Nodes()) Visit(node, new ExcelRichTextRun(string.Empty));
        return result;
        void Visit(XNode node, ExcelRichTextRun inherited) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            if (node is XText text) { result.Add(inherited.Clone(text.Value)); return; }
            if (node is not XElement element) return;
            var run = inherited.Clone();
            if (element.Name.Namespace != Html || !Tags.Contains(element.Name.LocalName)) context.Omitted("rich-text markup " + element.Name);
            else switch (element.Name.LocalName) {
                case "B": run.Bold = true; break;
                case "I": run.Italic = true; break;
                case "U": run.Underline = true; break;
                case "S": run.Strikethrough = true; break;
                case "Sub": run.VerticalTextAlignment = ExcelVerticalTextAlignment.Subscript; break;
                case "Sup": run.VerticalTextAlignment = ExcelVerticalTextAlignment.Superscript; break;
                case "Font":
                    foreach (XAttribute attribute in element.Attributes()) {
                        if (attribute.IsNamespaceDeclaration) continue;
                        if (attribute.Name.Namespace != Html && attribute.Name.Namespace != XNamespace.None) { context.Omitted("rich-text font attribute " + attribute.Name); continue; }
                        switch (attribute.Name.LocalName) {
                            case "Face": run.FontFamily = attribute.Value; break;
                            case "Size":
                                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(attribute.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double size) || double.IsNaN(size) || double.IsInfinity(size) || size <= 0 || size > 409) throw new InvalidDataException("Invalid rich-text font size.");
                                run.FontSize = OfficeLength.Points(size); break;
                            case "Color":
                                string color = attribute.Value;
                                if (color.Length != 7 || color[0] != '#' || !uint.TryParse(color.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)) throw new InvalidDataException("Invalid rich-text font color.");
                                run.Color = OfficeColor.Parse(color.Substring(1), OfficeColorSyntax.Hex); break;
                            default: context.Omitted("rich-text font attribute " + attribute.Name); break;
                        }
                    }
                    break;
            }
            if (element.Name.LocalName != "Font" && element.Attributes().Any(item => !item.IsNamespaceDeclaration)) context.Omitted("rich-text tag attributes");
            foreach (XNode child in element.Nodes()) Visit(child, run);
        }
    }

    internal static void Write(XmlWriter writer, OfficeXmlNode source, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        const int ns = OfficeXmlNamespaces.SpreadsheetML;
        foreach (OfficeXmlNode item in source.Children()) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            if (item.Is(ns, "t")) {
                string semantic = Utilities.ExcelSanitizer.DecodeXString(item.InnerText);
                SpreadsheetXmlWriter.VerifyText(semantic);
                writer.WriteString(semantic);
                continue;
            }
            if (!item.Is(ns, "r")) { context.Omitted("phonetic or unsupported rich-text content"); continue; }

            OfficeXmlNode properties = item.Child(ns, "rPr");
            string text = string.Concat(item.Children(ns, "t").ToList().Select(node => Utilities.ExcelSanitizer.DecodeXString(node.InnerText)));
            SpreadsheetXmlWriter.VerifyText(text);
            string? family = properties.Child(ns, "rFont").Attribute("val");
            double? size = properties.Child(ns, "sz").DoubleAttribute("val");
            string? argb = colors.Resolve(properties.Child(ns, "color"));
            int wrappers = 0;
            if (family != null || size.HasValue || argb != null) {
                writer.WriteStartElement("html", "Font", Html.NamespaceName);
                wrappers++;
                if (family != null) writer.WriteAttributeString("html", "Face", Html.NamespaceName, family);
                if (size.HasValue) writer.WriteAttributeString("html", "Size", Html.NamespaceName,
                    OfficeIMO.Core.Internal.OfficeRoundTripText.Format(size.Value, CultureInfo.InvariantCulture));
                if (argb != null) writer.WriteAttributeString("html", "Color", Html.NamespaceName, "#" + argb.Substring(argb.Length - 6));
            }

            OfficeXmlNode bold = properties.Child(ns, "b");
            OfficeXmlNode italic = properties.Child(ns, "i");
            OfficeXmlNode underline = properties.Child(ns, "u");
            OfficeXmlNode strike = properties.Child(ns, "strike");
            string? underlineKind = underline.Attribute("val");
            bool underlineEnabled = underline.Exists && underlineKind != "none";
            Add(SpreadsheetXmlStyles.FontEnabled(bold), "B");
            Add(SpreadsheetXmlStyles.FontEnabled(italic), "I");
            Add(underlineEnabled, "U");
            Add(SpreadsheetXmlStyles.FontEnabled(strike), "S");
            string? vertical = properties.Child(ns, "vertAlign").Attribute("val");
            Add(vertical == "subscript", "Sub");
            Add(vertical == "superscript", "Sup");
            if (bold.BooleanAttribute("val") == false || italic.BooleanAttribute("val") == false
                || underlineKind == "none" || strike.BooleanAttribute("val") == false)
                context.Omitted("explicit disabled rich-text emphasis");
            if (underlineKind is not (null or "none" or "single"))
                context.Omitted("rich-text underline style (single underline retained)");
            if (SpreadsheetXmlStyles.FontEnabled(properties.Child(ns, "outline")) || SpreadsheetXmlStyles.FontEnabled(properties.Child(ns, "shadow"))
                || SpreadsheetXmlStyles.FontEnabled(properties.Child(ns, "condense")) || SpreadsheetXmlStyles.FontEnabled(properties.Child(ns, "extend")))
                context.Omitted("rich-text font effects");
            writer.WriteString(text);
            while (wrappers-- > 0) writer.WriteEndElement();

            void Add(bool enabled, string name) {
                if (!enabled) return;
                writer.WriteStartElement("html", name, Html.NamespaceName);
                wrappers++;
            }
        }
    }
}
