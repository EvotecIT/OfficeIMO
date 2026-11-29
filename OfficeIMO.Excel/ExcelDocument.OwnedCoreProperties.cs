using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal bool TryReadOwnedCoreProperty(int ns, string name, out string? value) =>
            TryReadOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType);
                if (partName == null) return null;
                OfficeXmlTree tree = package.GetXml(partName);
                int property = tree.FindChild(tree.Root, ns, name);
                return property == OfficeXmlTree.NoNode ? null : tree.GetInnerText(property);
            }, out value);

        internal bool TrySetOwnedCoreProperty(int ns, string name, string? value) =>
            SourceFormat == ExcelFileFormat.Xlsx && TryEditOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType);
                if (partName == null && value == null) return true;
                SetOwnedCoreProperty(partName == null ? CreateOwnedCoreProperties(package) : package.GetXml(partName),
                    ns, name, value);
                return true;
            }, corePropertiesOnly: true);

        private static OfficeXmlTree CreateOwnedCoreProperties(OfficeOpcEditablePackage package) {
            string partName = NewCorePropertiesPartName;
            int number = 1;
            while (package.PartExists(partName)) {
                partName = "/docProps/core" + InvariantNumberText.Get(number++) + ".xml";
            }
            package.CreateBinaryPart(partName, CorePropertiesContentType, Encoding.UTF8.GetBytes(CreateCorePropertiesXml()));
            package.AddRelationship(null, OfficeOpcPackage.CorePropertiesRelationshipType, partName.Substring(1));
            return package.GetXml(partName);
        }

        private static void SetOwnedCoreProperty(OfficeXmlTree tree, int ns, string name, string? value) {
            int property = tree.FindChild(tree.Root, ns, name);
            if (value == null) {
                if (property != OfficeXmlTree.NoNode) tree.Remove(property);
                return;
            }

            System.Xml.XmlConvert.VerifyXmlChars(value);
            if (property == OfficeXmlTree.NoNode) {
                property = tree.CreateElement(ns, name);
                tree.Append(tree.Root, property);
                if (ns == OfficeXmlNamespaces.DublinCoreTerms) {
                    const string instanceNamespace = "http://www.w3.org/2001/XMLSchema-instance";
                    tree.DeclareNamespace(property, "dcterms", "http://purl.org/dc/terms/");
                    tree.DeclareNamespace(property, "xsi", instanceNamespace);
                    tree.SetAttribute(property, tree.Namespaces.GetId(instanceNamespace), "type", "dcterms:W3CDTF");
                }
            }
            tree.SetInnerText(property, value);
        }
    }
}
