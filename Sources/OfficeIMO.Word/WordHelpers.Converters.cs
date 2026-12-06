using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    internal static partial class WordHelpers {
        /// <summary>Converts a DOTX template to a DOCX document, removing its attached-template link.</summary>
        /// <param name="templatePath">The template file.</param>
        /// <param name="outputPath">The destination document.</param>
        public static void ConvertDotxToDocx(string templatePath, string outputPath) {
            const string attachedTemplate = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "attachedTemplate";
            byte[] template = File.ReadAllBytes(Path.GetFullPath(templatePath));
            using var source = new MemoryStream(template, writable: false);
            string main;
            string? settings;
            using (OfficeOpcPackage read = OfficeOpcPackage.Open(source, leaveOpen: true)) {
                main = read.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
                    ?? throw new InvalidOperationException("MainDocumentPart is missing in template.");
                if (!read.PartExists(main) || WordFormatCatalog.GetOpenXmlDescriptor(read.GetContentType(main)) == null) {
                    throw new InvalidDataException("The template package does not contain a Word main document part.");
                }
                settings = read.GetRelatedPartName(main, WordPackageView.SettingsRelationshipType);
            }

            source.Position = 0;
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source);
            package.SetOverride(main, WordPackageModel.DocumentMainContentType);
            if (settings != null && package.PartExists(settings)) {
                OfficeXmlTree settingsTree = package.GetXml(settings);
                var root = new OfficeXmlNode(settingsTree, settingsTree.Root);
                root.RemoveChildren(WordXml.W, "attachedTemplate");

                if (package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(settings))) {
                    OfficeXmlTree relationships = package.GetRelationships(settings);
                    var relationshipRoot = new OfficeXmlNode(relationships, relationships.Root);
                    for (OfficeXmlNode child = relationshipRoot.FirstChild; child.Exists;) {
                        OfficeXmlNode next = child.NextSibling;
                        if (child.Is(OfficeXmlNamespaces.PackageRelationships, "Relationship")
                            && child.Attribute("TargetMode") == "External"
                            && child.Attribute("Type") is { } type
                            && OfficeXmlNamespaces.NormalizeRelationshipType(type) == attachedTemplate) {
                            child.Remove();
                        }
                        child = next;
                    }
                }
            }

            using var output = new MemoryStream();
            package.Save(output);
            OfficeFileCommit.WriteAllBytes(outputPath, output.ToArray());
        }
    }
}
