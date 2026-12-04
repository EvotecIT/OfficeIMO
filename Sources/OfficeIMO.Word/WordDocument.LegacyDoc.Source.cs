using OfficeIMO.Word.LegacyDoc.Write;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// The package the native DOC writer reads: the document's parts as they would be saved now. A document still on
        /// OfficeIMO's own Open XML layer is read in place, after the changes a load and save through the SDK path would
        /// make; one whose save has to go through the SDK opens it here. An SDK-backed document has already been prepared
        /// for saving by the caller.
        /// </summary>
        internal LegacyDocSourcePackage OpenLegacyDocSource() {
            WordPackageModel model = Model;
            PrepareOwnedDocumentForSave(model);
            // The DOC writer reads what a save writes, application properties included.
            model.EnsureWithinCharacterLimit(atSave: true);
            return LegacyDocSourcePackage.FromModel(model);
        }

        private static bool IsLegacyDocTemplatePath(string filePath) =>
            string.Equals(Path.GetExtension(filePath), ".dot", StringComparison.OrdinalIgnoreCase);
    }
}
