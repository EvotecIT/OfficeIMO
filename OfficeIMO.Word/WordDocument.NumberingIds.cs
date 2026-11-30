using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const int NumberingNamespace = OfficeXmlNamespaces.WordprocessingML;
        private NumberingIdCache? _numberingIdCache;
        private int _numberingIdCacheDepth;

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
                    const string contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
                    partName = "/word/numbering.xml";
                    for (int suffix = 1; model.Package.PartExists(partName); suffix++) {
                        partName = "/word/numbering" + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
                    }

                    model.Package.CreateXmlPart(partName, contentType, NumberingNamespace, "numbering");
                    string directory = model.MainPartName.Substring(0, model.MainPartName.LastIndexOf('/') + 1);
                    string target = directory == "/word/" ? partName.Substring(directory.Length) : partName;
                    model.Package.AddRelationship(model.MainPartName, WordPackageView.NumberingRelationshipType, target,
                        id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
                }

                if (create) model.MarkChanged();
                OfficeXmlTree tree = model.Package.GetXml(partName);
                if (!IsDisposed) RegisterRunningStory(partName, tree);
                return new OfficeXmlNode(tree, tree.Root);
            }

            MainDocumentPart? mainPart = _wordprocessingDocument.MainDocumentPart;
            if (mainPart == null) {
                if (create) throw new InvalidOperationException("The document does not contain a main document part.");
                return OfficeXmlNode.None;
            }
            NumberingDefinitionsPart? part = mainPart.NumberingDefinitionsPart;
            if (part == null) {
                if (!create) return OfficeXmlNode.None;
                part = mainPart.AddNewPart<NumberingDefinitionsPart>();
            }
            if (create) part.Numbering ??= new Numbering();
            return OfficeXmlNode.FromSdk(part.Numbering);
        }

        /// <summary>Stores a picture referenced by the numbering part.</summary>
        internal string AddNumberingImage(Stream stream, OfficeImageFormat format) {
            if (_ownedModel is { } model) {
                string owner = WordOwnedSave.RelatedParts(model, WordPackageView.NumberingRelationshipType).First();
                return WordImage.StoreOwnedImage(model, owner, stream, format, "/media/");
            }

            NumberingDefinitionsPart numberingPart = _wordprocessingDocument.MainDocumentPart?.NumberingDefinitionsPart
                ?? throw new InvalidOperationException("The document does not contain a numbering part.");
            ImagePart part = numberingPart.AddImagePart(OfficeImageInfo.GetMimeType(format));
            part.FeedData(stream);
            return numberingPart.GetIdOfPart(part);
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
                return;
            }

            MainDocumentPart? main = _wordprocessingDocument.MainDocumentPart;
            if (main?.NumberingDefinitionsPart is { } numbering) main.DeletePart(numbering);
        }

        /// <summary>
        /// Remembers the next free list numbering ids while a converter adds many lists. Without it,
        /// every new list takes the maximum over all numbering definitions, so generation is quadratic
        /// in the number of lists. The remembered ids are used only while the numbering root and its last
        /// child are the ones seen at the previous allocation, so a definition appended by other code
        /// makes the next allocation rescan. Callers own the document for the whole scope and must not
        /// renumber or insert definitions in the middle of the numbering part in the meantime.
        /// </summary>
        internal IDisposable UseNumberingIdCache() {
            _numberingIdCacheDepth++;
            return new NumberingIdCacheScope(this);
        }

        internal void GetNextNumberingIds(OfficeXmlNode numbering, out int abstractId, out int numberId) {
            NumberingIdCache? cache = _numberingIdCache;
            if (_numberingIdCacheDepth > 0 &&
                cache != null &&
                cache.Numbering == numbering &&
                cache.LastChild == LastNumberingContent(numbering)) {
                abstractId = AvailableNumberingId(cache.NextAbstractId);
                numberId = AvailableNumberingId(cache.NextNumberId);
                return;
            }

            int? maxAbstractId = null;
            int? maxNumberId = null;
            foreach (OfficeXmlNode element in numbering.Children()) {
                if (element.Is(NumberingNamespace, "abstractNum")) {
                    int id = element.WInt32("abstractNumId") ?? 0;
                    maxAbstractId = maxAbstractId.HasValue ? Math.Max(maxAbstractId.Value, id) : id;
                } else if (element.Is(NumberingNamespace, "num")) {
                    int id = element.WInt32("numId") ?? 0;
                    maxNumberId = maxNumberId.HasValue ? Math.Max(maxNumberId.Value, id) : id;
                }
            }

            abstractId = maxAbstractId.HasValue ? AvailableNumberingId((long)maxAbstractId.Value + 1) : 0;
            numberId = maxNumberId.HasValue ? AvailableNumberingId((long)maxNumberId.Value + 1) : 1;
            if (_numberingIdCacheDepth > 0) {
                _numberingIdCache = new NumberingIdCache(numbering, LastNumberingContent(numbering), abstractId, numberId);
            }
        }

        /// <summary>Records definitions appended with ids from <see cref="GetNextNumberingIds"/>.</summary>
        internal void NumberingIdsUsed(OfficeXmlNode numbering, int abstractId, int numberId) {
            NumberingIdCache? cache = _numberingIdCache;
            if (_numberingIdCacheDepth == 0 || cache == null || cache.Numbering != numbering) {
                return;
            }

            _numberingIdCache = new NumberingIdCache(
                numbering,
                LastNumberingContent(numbering),
                Math.Max(cache.NextAbstractId, (long)abstractId + 1),
                Math.Max(cache.NextNumberId, (long)numberId + 1));
        }

        private static OfficeXmlNode LastNumberingContent(OfficeXmlNode numbering) {
            OfficeXmlNode last = numbering.LastChild;
            while (last.LocalName == "extLst") last = last.PreviousSibling;
            return last;
        }

        private static int AvailableNumberingId(long value) =>
            value <= int.MaxValue ? (int)value : throw new InvalidOperationException("The numbering identifier range is exhausted.");

        private sealed class NumberingIdCache {
            internal NumberingIdCache(OfficeXmlNode numbering, OfficeXmlNode lastChild, long nextAbstractId, long nextNumberId) {
                Numbering = numbering;
                LastChild = lastChild;
                NextAbstractId = nextAbstractId;
                NextNumberId = nextNumberId;
            }

            internal OfficeXmlNode Numbering { get; }
            internal OfficeXmlNode LastChild { get; }
            internal long NextAbstractId { get; }
            internal long NextNumberId { get; }
        }

        private sealed class NumberingIdCacheScope : IDisposable {
            private WordDocument? _document;

            internal NumberingIdCacheScope(WordDocument document) => _document = document;

            public void Dispose() {
                WordDocument? document = _document;
                if (document == null) {
                    return;
                }

                _document = null;
                if (--document._numberingIdCacheDepth == 0) {
                    document._numberingIdCache = null;
                }
            }
        }
    }
}
