using OfficeIMO.Word.LegacyDoc.Write;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// The package the native DOC writer reads: the document's parts as they would be saved now, read in place after
        /// the same preparation a save applies.
        /// </summary>
        internal LegacyDocSourcePackage OpenLegacyDocSource() {
            WordPackageModel model = Model;
            PrepareOwnedDocumentForSave(model);
            // The DOC writer reads what a save writes, application properties included.
            model.EnsureWithinCharacterLimit(atSave: true);
            return LegacyDocSourcePackage.FromModel(model);
        }

        /// <summary>
        /// A private copy of the package the DOC writer reads, for a save that leaves out content the format can't
        /// hold without changing this document.
        /// </summary>
        internal LegacyDocSourcePackage OpenLegacyDocSourceCopy() {
            WordPackageModel model = Model;
            PrepareOwnedDocumentForSave(model);
            model.EnsureWithinCharacterLimit(atSave: true);
            using var copy = new MemoryStream();
            model.Package.Save(copy);
            return LegacyDocSourcePackage.Open(copy.ToArray(), model.MaximumCharactersInPart);
        }

        private static bool IsLegacyDocTemplatePath(string filePath) =>
            string.Equals(Path.GetExtension(filePath), ".dot", StringComparison.OrdinalIgnoreCase);
    }
}
