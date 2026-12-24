using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const int NumberingNamespace = OfficeXmlNamespaces.WordprocessingML;

        /// <summary>
        /// The root element of the numbering part, or <see cref="OfficeXmlNode.None"/> when there is none. With
        /// <paramref name="create"/>, a missing part and root are added.
        /// </summary>
        internal OfficeXmlNode GetNumberingNode(bool create) {
            WordPackageModel? model = _ownedModel ?? (!create && IsDisposed ? DisposedReadModel : null);
            if (model != null) {
                string? partName = WordOwnedSave.RelatedParts(model, WordPackageView.NumberingRelationshipType).FirstOrDefault();
                if (partName == null && !create) return OfficeXmlNode.None;
                if (partName == null) {
                    partName = model.Package.FreePartName("/word/numbering", ".xml", firstNumber: 1);

                    model.Package.CreateXmlPart(partName, WordPackageView.NumberingContentType, NumberingNamespace, "numbering");
                    string directory = model.MainPartName.Substring(0, model.MainPartName.LastIndexOf('/') + 1);
                    string target = directory == "/word/" ? partName.Substring(directory.Length) : partName;
                    model.Package.AddRelationship(model.MainPartName, WordPackageView.NumberingRelationshipType, target,
                        id: OfficeOpcEditablePackage.RandomRelationshipId());
                }

                if (create) model.MarkChanged();
                OfficeXmlTree tree = model.Package.GetXml(partName);
                if (!IsDisposed) RegisterRunningStory(partName, tree);
                return new OfficeXmlNode(tree, tree.Root);
            }

            if (create) throw new ObjectDisposedException(nameof(WordDocument));
            return OfficeXmlNode.None;
        }

        /// <summary>Stores a picture referenced by the numbering part.</summary>
        internal string AddNumberingImage(Stream stream, OfficeImageFormat format) {
            WordPackageModel model = Model;
            string owner = WordOwnedSave.RelatedParts(model, WordPackageView.NumberingRelationshipType).First();
            return WordImage.StoreOwnedImage(model, owner, OfficeIMO.Core.Internal.OfficeStreamReader.ReadRemainingBytes(stream), format, "/media/");
        }

        /// <summary>Removes the numbering part when no definitions remain.</summary>
        internal void RemoveNumberingPart() {
            if (_ownedModel is { } model) {
                string? part = WordOwnedSave.RelatedParts(model, WordPackageView.NumberingRelationshipType).FirstOrDefault();
                if (part == null) return;

                OfficeXmlTree relationships = model.Package.GetRelationships(model.MainPartName);
                OfficeXmlNode root = new OfficeXmlNode(relationships, relationships.Root);
                foreach (OfficeXmlNode relationship in root.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    string? id = relationship.Attribute("Id");
                    if (id == null || model.Package.GetRelationshipTarget(model.MainPartName, id) != part) continue;
                    relationship.Remove();
                    break;
                }
                RetireOwnedRunningStories(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { part });
                model.Package.DeletePart(part);
                model.MarkChanged();
            }
        }

        internal void GetNextNumberingIds(OfficeXmlNode numbering, out int abstractId, out int numberId) {
            long? highestAbstractId = WordHighestId.Read(numbering, "abstractNum", "abstractNumId");
            long? highestNumberId = WordHighestId.Read(numbering, "num", "numId");
            abstractId = highestAbstractId.HasValue ? AvailableNumberingId(highestAbstractId.Value + 1) : 0;
            numberId = highestNumberId.HasValue ? AvailableNumberingId(highestNumberId.Value + 1) : 1;
        }

        private static int AvailableNumberingId(long value) =>
            value <= int.MaxValue ? (int)value : throw new InvalidOperationException("The numbering identifier range is exhausted.");
    }
}
