using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// The relationship side of layout materialization: moving content between parts together with the relationships it
    /// uses, releasing relationships materialization no longer uses, and restoring notes after rejected content.
    /// </summary>
    public partial class PowerPointSlide {
        /// <summary>Transfers a layout-owned text frame without replacing its native wrapper or body.</summary>
        internal void AdoptLayoutTextBox(PowerPointTextBox box) {
            AdoptLayoutShape(box);
        }

        /// <summary>Moves a materialized shape together with its interaction relationships.</summary>
        internal void AdoptLayoutShape(PowerPointShape box) {
            if (ReferenceEquals(box.OwnerSlide, this) || TryAdoptPackageLayoutShape(box)) return;
            var drawing = box.Element.Descendants<NonVisualDrawingProperties>().First();
            foreach (var child in box.Element.ChildElements) {
                // Paragraphs and table rows bind individually: detached later slices still own source IDs.
                if (child is TextBody || box is PowerPointTable && child is A.Graphic) continue;
                RehomeLayoutRelationships(child, box.RelationshipOwnerPart, SlidePart);
            }
            box.OwnerSlide?.ShapeList.Remove(box);
            if (box.Element.Parent != null) box.Element.Remove();
            drawing.Id = AllocateShapeId();
            drawing.Name = GenerateUniqueName(box.Name ?? "Content");
            SlideRoot.CommonSlideData!.ShapeTree!.Append(box.Element);
            box.AttachTo(this, SlidePart);
            ShapeList.Add(box);
        }

        /// <summary>
        /// Gives <paramref name="element"/>, which moves to this slide from <paramref name="source"/>, relationships of this
        /// slide to the same targets, and points its relationship ids at them. Content already on this slide is left as it is.
        /// </summary>
        internal void RehomeLayoutRelationships(OfficeXmlNode element, PowerPointPartRef source) {
            if (source.IsNone || source.Equals(PartRef)) return;
            PowerPointPartRef current = source.Current;
            PowerPointPartRef targetPart = PartRef;
            if (element.Tree != null && !current.IsSdk && !targetPart.IsSdk && OwnerDocument is { } owner &&
                ReferenceEquals(current.Document, owner)) {
                RehomePackageLayoutRelationships(owner, element, current, targetPart);
                return;
            }
            if (current.SdkPart == null && current.Document is { } document) {
                _ = document.OpenXmlDocument;
                current = source.Current;
            }
            if (current.SdkPart is not OpenXmlPart part || ReferenceEquals(part, SlidePart)) return;
            OpenXmlElement target = element.SdkElement as OpenXmlElement
                ?? throw new InvalidOperationException("The content to move is not held in an SDK part.");
            RehomeLayoutRelationships(target, part, SlidePart);
        }

        internal static void RehomeLayoutRelationships(OpenXmlElement element, OpenXmlPart? source, SlidePart target) {
            if (source == null || ReferenceEquals(source, target)) return;
            var ids = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var node in new[] { element }.Concat(element.Descendants())) {
                foreach (var attribute in node.GetAttributes().ToArray()) {
                    if (attribute.NamespaceUri != PowerPointUtils.RelationshipIdNamespace || string.IsNullOrEmpty(attribute.Value)) continue;
                    string id = attribute.Value!;
                    if (!ids.TryGetValue(id, out string? replacement)) {
                        var audio = PowerPointEmbeddedSound.Find(source, id);
                        var hyperlink = source.HyperlinkRelationships.FirstOrDefault(r => r.Id == id);
                        var part = source.Parts.FirstOrDefault(p => p.RelationshipId == id).OpenXmlPart;
                        var external = source.ExternalRelationships.FirstOrDefault(r => r.Id == id);
                        if (audio != null) replacement = target.AddAudioReferenceRelationship(audio).Id;
                        else if (hyperlink != null) replacement = target.HyperlinkRelationships
                            .FirstOrDefault(candidate => candidate.Uri == hyperlink.Uri && candidate.IsExternal == hyperlink.IsExternal)?.Id
                            ?? target.AddHyperlinkRelationship(hyperlink.Uri, hyperlink.IsExternal).Id;
                        else if (part != null) {
                            target.AddPart(part);
                            replacement = target.GetIdOfPart(part);
                        } else if (external != null) replacement = target.AddExternalRelationship(external.RelationshipType, external.Uri).Id;
                        else continue;
                        ids.Add(id, replacement);
                    }
                    node.SetAttribute(new OpenXmlAttribute(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, replacement));
                }
            }
        }

        /// <summary>Release source references only after every detached continuation slice has bound.</summary>
        internal void RemoveUnusedMaterializationRelationships() {
            PowerPointPartRef owner = PartRef;
            if (owner.Document?.TryCollectUnusedPackageLayoutContent(owner) == true) return;
            SlidePart part = SlidePart;
            var used = new HashSet<string>(part.Slide!.Descendants().SelectMany(node => node.GetAttributes())
                .Where(attribute => attribute.NamespaceUri == PowerPointUtils.RelationshipIdNamespace)
                .Select(attribute => attribute.Value).OfType<string>(), StringComparer.Ordinal);
            foreach (var link in part.HyperlinkRelationships.Where(link => !used.Contains(link.Id)).ToArray())
                part.DeleteReferenceRelationship(link);
            var audio = part.DataPartReferenceRelationships.OfType<AudioReferenceRelationship>()
                .Where(link => !used.Contains(link.Id)).ToArray();
            var media = audio.Select(link => link.DataPart).OfType<MediaDataPart>().ToArray();
            foreach (var link in audio) part.DeleteReferenceRelationship(link);
            PowerPointEmbeddedSound.RemoveUnreferencedMediaDataParts((PresentationDocument)part.OpenXmlPackage, media);
            foreach (var child in part.Parts.Where(child => child.OpenXmlPart is ImagePart or ChartPart
                         && !used.Contains(child.RelationshipId)).ToArray())
                part.DeletePart(child.RelationshipId);
        }

        /// <summary>Captures notes so rejected collected content can restore its original text and relationships.</summary>
        internal Action CaptureLayoutNotesRollback() =>
            OwnerDocument?.CapturePackageLayoutNotesRollback(this) ?? throw new InvalidOperationException("The slide is not part of a presentation.");
    }
}
