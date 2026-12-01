using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        internal static string? Attribute(this OfficeXmlNode element, string namespaceUri, string localName) =>
            element.Tree is { } tree ? tree.GetAttribute(element.Node, tree.Namespaces.GetId(namespaceUri), localName) : null;

        internal static string? LookupNamespace(this OfficeXmlNode element, string prefix) =>
            element.Tree?.LookupNamespace(element.Node, prefix);

        internal static void SetAttribute(this OfficeXmlNode element, string namespaceUri, string localName, string? value) {
            OfficeXmlTree tree = element.Tree ?? throw new InvalidOperationException("There is no element to set the attribute on.");
            element.SetAttribute(tree.Namespaces.GetId(namespaceUri), localName, value);
        }

        // Thumbnail extracted from Assets/PowerPointTemplates/PowerPointBlank.pptx (docProps/thumbnail.jpeg)
        internal static readonly Lazy<byte[]> TableStylesBytes =
            new(() => LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.tableStyles.xml"));
    }
}
