using System.Security.Cryptography;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string CreationIdNamespace = "http://schemas.microsoft.com/office/drawing/2014/main";
        private const string CreationIdExtension = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}";

        /// <summary>
        /// Gives new shapes a creation id on changed slides that already use them. PowerPoint names a shape by it when
        /// several people edit a slide, because two of them can add shapes with the same number.
        /// </summary>
        private static void CompleteCreationIds(OfficeOpcEditablePackage package) {
            foreach (string name in package.PartNames.ToArray()) {
                if (package.GetContentType(name) != OfficeOpcContentTypes.Slide || package.GetParsedXml(name) is not { IsParsed: true, IsChanged: true } tree) continue;
                var root = new OfficeXmlNode(tree, tree.Root);
                OfficeXmlNode shapes = root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");
                var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var missing = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode node in SelfAndDescendants(shapes, extensions: false)) {
                    if (node == shapes || PowerPointShape.NonVisualDrawingElement(node, create: false) is not { Exists: true } drawing) continue;
                    if (CreationId(drawing) is { } id) used.Add(id);
                    else missing.Add(drawing);
                }
                if (used.Count == 0) continue;
                foreach (OfficeXmlNode drawing in missing) AddCreationId(drawing, used);
            }
        }

        internal static string? CreationId(OfficeXmlNode drawing) {
            foreach (OfficeXmlNode extension in drawing.Child(OfficeXmlNamespaces.DrawingML, "extLst").Children(OfficeXmlNamespaces.DrawingML, "ext")) {
                if (!string.Equals(extension.Attribute("uri"), CreationIdExtension, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (OfficeXmlNode child in extension.Children()) {
                    if (child.LocalName == "creationId" && child.Attribute("id") is { Length: > 0 } id) return id;
                }
            }
            return null;
        }

        // The id follows the shape itself, so the same edit saves the same file.
        private static void AddCreationId(OfficeXmlNode drawing, HashSet<string> used) {
            byte[] content = drawing.Parent.Parent.OuterXml();
            string id;
            byte attempt = 0;
            using (SHA256 hash = SHA256.Create()) {
                do {
                    byte[] bytes = hash.ComputeHash(content.Concat(new[] { attempt++ }).ToArray());
                    Array.Resize(ref bytes, 16);
                    bytes[7] = (byte)(bytes[7] & 0x0F | 0x40);
                    bytes[8] = (byte)(bytes[8] & 0x3F | 0x80);
                    id = new Guid(bytes).ToString("B").ToUpperInvariant();
                } while (!used.Add(id));
            }
            OfficeXmlNode extensions = drawing.Child(OfficeXmlNamespaces.DrawingML, "extLst");
            if (extensions.IsNone) extensions = drawing.Append(drawing.CreateElement(OfficeXmlNamespaces.DrawingML, "extLst"));
            OfficeXmlNode extension = extensions.Append(drawing.CreateElement(OfficeXmlNamespaces.DrawingML, "ext"));
            extension.SetAttribute("uri", CreationIdExtension);
            OfficeXmlNode creation = extension.Append(drawing.CreateElement(CreationIdNamespace, "creationId", "a16"));
            creation.DeclareNamespace("a16", CreationIdNamespace);
            creation.SetAttribute("id", id);
        }
    }
}
