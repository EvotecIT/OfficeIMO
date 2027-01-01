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
        /// <param name="drawn">Whether the text is drawn on this machine, with a replacement for a missing font. Office shows stored text in the real font.</param>
        internal static bool TryCalculate(XDocument data, Func<string, XElement?> readPart, long width, long height, string fontFamily,
            OfficeXmlNode colorScheme, OfficeXmlNode colorMap, out XDocument drawing, out string? reason, bool drawn) {
            drawing = null!;
            XElement? definition = readPart("lo");
            // Word diagrams of version 4.1 and before, in which every item would fill the whole frame.
            if (definition != null && !definition.Descendants(Dgm + "alg").Any()) {
                reason = "The layout definition has no algorithm.";
                return false;
            }
            return OfficeDiagramLayoutDrawing.TryCreate(data.Root, definition, readPart("cs"), readPart("qs"), width / 12700D, height / 12700D, fontFamily,
                color => Resolve(color, colorScheme, colorMap), out drawing, out reason, drawn);
        }

        /// <summary>
        /// The text colours that the colours of a diagram give the shapes of its stored drawing, by the identifier of the shape. Office
        /// leaves them out of that drawing. Colours that can't be read give none, so that the drawing keeps its own.
        /// </summary>
        /// <param name="data">The diagram data.</param>
        /// <param name="readPart">Reads the colours by their name in the frame (<c>cs</c>), or gives null when there are none.</param>
        /// <param name="colorScheme">The colour scheme of the theme.</param>
        /// <param name="colorMap">What the text and background colours stand for, or none.</param>
        /// <param name="unreadable">Whether the colours can't be read.</param>
        internal static IReadOnlyDictionary<string, OfficeIMO.OfficeColor>? ReadTextColors(XDocument data, Func<string, XElement?> readPart,
            OfficeXmlNode colorScheme, OfficeXmlNode colorMap, out bool unreadable) {
            unreadable = false;
            try {
                return OfficeDiagramLayoutDrawing.ReadTextColors(data.Root, readPart("cs"), color => Resolve(color, colorScheme, colorMap));
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or KeyNotFoundException or ArgumentOutOfRangeException or
                InvalidDataException or FormatException or OverflowException or XmlException) {
                unreadable = true;
                return null;
            }
        }

        private static OfficeIMO.OfficeColor? Resolve(XElement color, OfficeXmlNode colorScheme, OfficeXmlNode colorMap) {
            OfficeXmlTree tree = Parse(new XElement(XName.Get("color", OfficeXmlNamespaces.KnownUri(D)!), color));
            return OfficeXmlThemeColors.ResolveColor(new OfficeXmlNode(tree, tree.Root), colorScheme, colorMap: colorMap);
        }

        /// <summary>A part of a diagram as an element. A part that is not well-formed or too long throws, so that no drawing is written without its colours or style.</summary>
        internal static XElement ReadDefinition(Stream stream, long maximumCharacters) {
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = maximumCharacters
            });
            return XElement.Load(reader);
        }

        /// <summary>A calculated drawing as a tree of its own.</summary>
        internal static OfficeXmlTree Parse(XElement element) => Parse(System.Text.Encoding.UTF8.GetBytes(element.ToString(SaveOptions.DisableFormatting)));
    }
}
