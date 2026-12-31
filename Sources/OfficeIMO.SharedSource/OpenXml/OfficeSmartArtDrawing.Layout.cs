using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal {
    internal sealed partial class OfficeSmartArtDrawing {
        private static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

        /// <summary>
        /// Lays a diagram out by the definition in its file and gives the drawing that Office would store, for a diagram
        /// without a stored drawing or with an outdated one. False with the reason when the definition can't be followed.
        /// </summary>
        /// <param name="data">The diagram data.</param>
        /// <param name="readPart">Reads the layout, colours or quick style by its name in the frame (<c>lo</c>, <c>cs</c>, <c>qs</c>), or gives null when there is none.</param>
        /// <param name="width">The width of the frame in EMUs.</param>
        /// <param name="height">The height of the frame in EMUs.</param>
        /// <param name="fontFamily">The body font of the theme.</param>
        /// <param name="colorScheme">The colour scheme of the theme.</param>
        /// <param name="colorMap">What the text and background colours stand for, or none.</param>
        /// <param name="drawing">The drawing.</param>
        /// <param name="reason">Why there is no drawing.</param>
        internal static bool TryCalculate(XDocument data, Func<string, XElement?> readPart, long width, long height, string fontFamily,
            OfficeXmlNode colorScheme, OfficeXmlNode colorMap, out XDocument drawing, out string? reason) {
            drawing = null!;
            XElement? definition = readPart("lo");
            // The diagrams that this library creates have a renderer of their own.
            if (definition != null && definition.Element(Dgm + "sampData") == null
                && definition.Element(Dgm + "catLst")?.Elements(Dgm + "cat").Select(category => (string?)category.Attribute("pri")).Distinct().ToList() is { Count: 1 } priorities && priorities[0] == "400") {
                reason = "The layout definition is one that OfficeIMO writes.";
                return false;
            }
            // Word diagrams of version 4.1 and before, in which every item would fill the whole frame.
            if (definition != null && !definition.Descendants(Dgm + "alg").Any()) {
                reason = "The layout definition has no algorithm.";
                return false;
            }
            return OfficeDiagramLayoutDrawing.TryCreate(data.Root, definition, readPart("cs"), readPart("qs"), width / 12700D, height / 12700D, fontFamily, Resolve, out drawing, out reason);

            OfficeIMO.OfficeColor? Resolve(XElement color) {
                OfficeXmlTree tree = Parse(new XElement(XName.Get("color", OfficeXmlNamespaces.KnownUri(D)!), color));
                return OfficeXmlThemeColors.ResolveColor(new OfficeXmlNode(tree, tree.Root), colorScheme, colorMap: colorMap);
            }
        }

        /// <summary>A part of a diagram as an element, or null when it isn't well-formed or has more characters than a drawing may have.</summary>
        internal static XElement? ReadDefinition(Stream stream, long maximumCharacters) {
            try {
                using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = maximumCharacters
                });
                return XElement.Load(reader);
            } catch (XmlException) {
                return null;
            }
        }

        /// <summary>A calculated drawing as a tree of its own.</summary>
        internal static OfficeXmlTree Parse(XElement element) => Parse(System.Text.Encoding.UTF8.GetBytes(element.ToString(SaveOptions.DisableFormatting)));
    }
}
