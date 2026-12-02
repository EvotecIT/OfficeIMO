using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {
    internal sealed partial class WordDocumentMerge {
        private const int MaximumPartCopyDepth = 128;
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>
        /// Points relationship attributes (r:id, r:embed, ...) of imported content at copies of the source parts,
        /// hyperlinks and external targets in the destination container.
        /// </summary>
        private void RemapRelationshipIds(OfficeXmlNode element, WordPartView source, WordPartView destination) {
            if (!_relationshipMaps.TryGetValue((source.PartName, destination.PartName), out Dictionary<string, string>? map)) {
                map = new Dictionary<string, string>(StringComparer.Ordinal);
                _relationshipMaps[(source.PartName, destination.PartName)] = map;
            }

            Remap(element);
            foreach (OfficeXmlNode child in EnumerateImportedReferences(element)) Remap(child);

            void Remap(OfficeXmlNode node) {
                RemapAttributes(node);
                if (!node.Is(A, "blip")) return;

                // The SVG part is an explicit dependency of a DrawingML picture. Resolve that relationship
                // at its schema position and leave other extension content opaque.
                foreach (OfficeXmlNode svgExtension in node.Child(A, "extLst").Children(A, "ext")) {
                    OfficeXmlNode svg = svgExtension.Child("http://schemas.microsoft.com/office/drawing/2016/SVG/main", "svgBlip");
                    if (svg.Exists) RemapAttributes(svg);
                    const string Drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
                    OfficeXmlNode imageProperties = svgExtension.Child(Drawing2010, "imgProps");
                    foreach (OfficeXmlNode layer in imageProperties.Children()) {
                        if (layer.Is(Drawing2010, "imgLayer")) RemapAttributes(layer);
                    }
                }
            }

            void RemapAttributes(OfficeXmlNode node) {
                if (!WordXmlNodes.AnyAttribute(node, static (_, ns, _) => ns == RelationshipNamespace)) return;
                foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(node)) {
                    if (attribute.NamespaceUri != RelationshipNamespace || string.IsNullOrEmpty(attribute.Value)) continue;
                    string newId = EnsureRelationship(attribute.Value, source, destination, map);
                    if (newId != attribute.Value)
                        WordXmlNodes.SetAttribute(node, attribute.Prefix, attribute.NamespaceUri, attribute.LocalName, newId);
                }
            }
        }

        private string EnsureRelationship(string relationshipId, WordPartView source, WordPartView destination, Dictionary<string, string> map) {
            if (!_owned) {
                return EnsureRelationship(relationshipId, (OpenXmlPartContainer)source.SdkPart!, (OpenXmlPartContainer)destination.SdkPart!, map);
            }
            if (map.TryGetValue(relationshipId, out string? mapped)) return mapped;
            string newId = OwnedEnsureRelationship(relationshipId, source.PartName, destination.PartName);
            map[relationshipId] = newId;
            return newId;
        }

        private WordPartView EnsureDestinationStory(string relationship) {
            if (_owned) return OwnedEnsureDestinationStory(relationship);
            OpenXmlPart story;
            switch (relationship) {
                case WordPackageView.FootnotesRelationshipType:
                    FootnotesPart footnotes = _destinationMain!.FootnotesPart ?? _destinationMain!.AddNewPart<FootnotesPart>();
                    if (footnotes.Footnotes == null) WordDocument.GenerateFootNotesPart1Content(footnotes);
                    story = footnotes;
                    break;
                case WordPackageView.EndnotesRelationshipType:
                    EndnotesPart endnotes = _destinationMain!.EndnotesPart ?? _destinationMain!.AddNewPart<EndnotesPart>();
                    if (endnotes.Endnotes == null) WordDocument.GenerateEndNotesPart1Content(endnotes);
                    story = endnotes;
                    break;
                case WordPackageView.CommentsRelationshipType:
                    WordComment.GetCommentsPart(_destination);
                    story = _destinationMain!.WordprocessingCommentsPart!;
                    break;
                case CommentsExtendedRelationship:
                    WordComment.GetCommentsExPart(_destination);
                    story = _destinationMain!.WordprocessingCommentsExPart!;
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(relationship));
            }
            return WordPackageView.For(_destination).SdkPart(story);
        }

        private string EnsureRelationship(string relationshipId, OpenXmlPartContainer source, OpenXmlPartContainer destination, Dictionary<string, string> map) {
            if (map.TryGetValue(relationshipId, out string? mapped)) {
                return mapped;
            }

            string newId;
            if (source.TryGetPartById(relationshipId, out OpenXmlPart? sourcePart)) {
                OpenXmlPart destinationPart = ClonePart(sourcePart, destination);
                newId = GetOrCreateRelationshipId(destination, destinationPart);
            } else if (WordHyperLink.FindHyperlinkRelationship(source, relationshipId) is HyperlinkRelationship hyperlink) {
                newId = destination.AddHyperlinkRelationship(hyperlink.Uri, hyperlink.IsExternal).Id;
            } else if (source.ExternalRelationships.FirstOrDefault(_ => _.Id == relationshipId) is ExternalRelationship external) {
                newId = destination.AddExternalRelationship(external.RelationshipType, external.Uri).Id;
            } else {
                newId = relationshipId;
            }

            map[relationshipId] = newId;
            return newId;
        }

        private OpenXmlPart ClonePart(OpenXmlPart sourcePart, OpenXmlPartContainer destination) {
            if (_partMap.TryGetValue(sourcePart, out OpenXmlPart? existing)) {
                return existing;
            }

            ValidatePartCopyDepth(sourcePart);
            OpenXmlPart cloned = destination.AddPart(sourcePart);
            _partMap[sourcePart] = cloned;
            CopyPartRelationships(sourcePart, cloned, depth: 0);
            return cloned;
        }

        private static void ValidatePartCopyDepth(OpenXmlPart root) {
            var visited = new HashSet<OpenXmlPart>();
            var pending = new Stack<(OpenXmlPart Part, int Depth)>();
            pending.Push((root, 0));
            while (pending.Count > 0) {
                (OpenXmlPart part, int depth) = pending.Pop();
                if (!visited.Add(part)) continue;
                if (depth >= MaximumPartCopyDepth)
                    throw new InvalidDataException($"Word package part dependencies exceed the supported limit of {MaximumPartCopyDepth} levels.");
                // Visit the same first encounters as the package copy, which copies each physical part once.
                foreach (IdPartPair child in part.Parts.Reverse()) pending.Push((child.OpenXmlPart, depth + 1));
            }
        }

        /// <summary>
        /// Makes sure the copied part has the related parts and links of its source under the same relationship ids,
        /// since its content refers to them by id.
        /// </summary>
        private void CopyPartRelationships(OpenXmlPart sourcePart, OpenXmlPart cloned, int depth) {
            if (depth >= MaximumPartCopyDepth)
                throw new InvalidDataException($"Word package part dependencies exceed the supported limit of {MaximumPartCopyDepth} levels.");
            // AddPart copies stored XML; loaded stories can contain unsaved edits and a different table order.
            if (sourcePart.IsRootElementLoaded) {
                if (sourcePart is HeaderPart { Header: { } sourceHeader } && cloned is HeaderPart headerPart) {
                    headerPart.Header = (Header)sourceHeader.CloneNode(true);
                    WordTable.CopyGridNormalizationState(OfficeXmlNode.FromSdk(sourceHeader), OfficeXmlNode.FromSdk(headerPart.Header));
                } else if (sourcePart is FooterPart { Footer: { } sourceFooter } && cloned is FooterPart footerPart) {
                    footerPart.Footer = (Footer)sourceFooter.CloneNode(true);
                    WordTable.CopyGridNormalizationState(OfficeXmlNode.FromSdk(sourceFooter), OfficeXmlNode.FromSdk(footerPart.Footer));
                }
            }

            foreach (ExternalRelationship external in sourcePart.ExternalRelationships) {
                if (!cloned.ExternalRelationships.Any(_ => _.Id == external.Id)) {
                    cloned.AddExternalRelationship(external.RelationshipType, external.Uri, external.Id);
                }
            }

            foreach (HyperlinkRelationship hyperlink in sourcePart.HyperlinkRelationships) {
                if (WordHyperLink.FindHyperlinkRelationship(cloned, hyperlink.Id) == null) {
                    cloned.AddHyperlinkRelationship(hyperlink.Uri, hyperlink.IsExternal, hyperlink.Id);
                }
            }

            foreach (IdPartPair child in sourcePart.Parts) {
                if (cloned.TryGetPartById(child.RelationshipId, out OpenXmlPart? copiedChild)) {
                    if (!_partMap.ContainsKey(child.OpenXmlPart)) {
                        _partMap[child.OpenXmlPart] = copiedChild;
                        CopyPartRelationships(child.OpenXmlPart, copiedChild, depth + 1);
                    }

                    continue;
                }

                OpenXmlPart added = cloned.AddPart(child.OpenXmlPart, child.RelationshipId);
                if (!_partMap.ContainsKey(child.OpenXmlPart)) {
                    _partMap[child.OpenXmlPart] = added;
                }

                CopyPartRelationships(child.OpenXmlPart, added, depth + 1);
            }
        }

        private static string GetOrCreateRelationshipId(OpenXmlPartContainer container, OpenXmlPart part) {
            foreach (IdPartPair pair in container.Parts) {
                if (ReferenceEquals(pair.OpenXmlPart, part)) {
                    return pair.RelationshipId;
                }
            }

            return container.CreateRelationshipToPart(part);
        }
    }
}
