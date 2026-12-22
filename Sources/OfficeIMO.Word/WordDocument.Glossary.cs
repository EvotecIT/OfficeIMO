using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        internal const string GlossaryRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "glossaryDocument";
        internal const string GlossaryContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml";

        /// <summary>The <c>w:glossaryDocument</c> root of the package's glossary part, created when asked for and missing.</summary>
        internal static OfficeXmlNode GetGlossaryRoot(WordPackageModel model, bool create) {
            string? name = WordOwnedSave.RelatedParts(model, GlossaryRelationshipType).FirstOrDefault();
            OfficeXmlTree tree;
            if (name != null) {
                tree = model.Package.GetXml(name);
            } else {
                if (!create) return default;
                string partName = model.Package.FreePartName("/word/glossary/document", ".xml");
                _ = model.Package.GetRelationships(model.MainPartName);
                tree = model.Package.CreateXmlPart(partName, GlossaryContentType, OfficeXmlNamespaces.WordprocessingML, "glossaryDocument");
                // Word finds the glossary by its relationship type, so no markup names this id: the next free one keeps
                // the package the same each time the part is added.
                model.Package.AddRelationship(model.MainPartName, GlossaryRelationshipType, OfficeOpcPartNames.GetRelativeTarget(model.MainPartName, partName));
                model.MarkChanged();
            }
            return new OfficeXmlNode(tree, tree.Root);
        }

        private WordBuildingBlocks? _buildingBlocks;

        /// <summary>
        /// The document's building blocks: AutoText entries, Quick Parts and the other galleries kept in its glossary
        /// document.
        /// </summary>
        public WordBuildingBlocks BuildingBlocks => _buildingBlocks ??= new WordBuildingBlocks(this);
    }
}
