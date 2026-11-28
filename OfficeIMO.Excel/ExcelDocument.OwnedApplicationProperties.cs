using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal bool TryReadOwnedApplicationProperty(string name, out string? value) =>
            TryReadOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, ApplicationPropertiesRelationshipType);
                if (partName == null) return null;
                OfficeXmlNode root = ReadPartRoot(package, partName);
                return root.Child(OfficeXmlNamespaces.ExtendedProperties, name).InnerText;
            }, out value);

        internal bool TrySetOwnedApplicationProperty(string name, string value) =>
            TryEditOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, ApplicationPropertiesRelationshipType);
                if (partName == null) {
                    partName = "/docProps/app.xml";
                    int number = 1;
                    while (package.PartExists(partName)) {
                        partName = "/docProps/app" + InvariantNumberText.Get(number++) + ".xml";
                    }
                    string xml = _deferredCreated ? CreatedApplicationPropertiesXml
                        : "<?xml version=\"1.0\" encoding=\"utf-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" />";
                    package.CreateBinaryPart(partName, ExtendedPropertiesContentType, Encoding.UTF8.GetBytes(xml));
                    package.AddRelationship(null, ApplicationPropertiesRelationshipType, partName.Substring(1));
                }

                ExcelApplicationProperties.SetProperty(ReadPartRoot(package, partName), name, value);
                return true;
            }, preserveCalculationChain: true);
    }
}
