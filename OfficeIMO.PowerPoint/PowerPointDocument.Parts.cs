using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Finds the internal target of a package-level relationship.</summary>
        internal OpenXml.PowerPointPartRef RootRelatedPart(string relationshipType) {
            if (_sdkDocument is { } document) {
                return OpenXml.PowerPointPartRef.FromSdk(document.Parts.FirstOrDefault(pair =>
                    pair.OpenXmlPart.RelationshipType == relationshipType).OpenXmlPart);
            }
            return ReadablePackage is { } package && FirstRelated(package, null, relationshipType, out _) is { } name
                ? OpenXml.PowerPointPartRef.Package(this, name)
                : default;
        }

        private const int MaxPartCloneDepth = 128;

        private void LoadExistingSlides() {
            if (PresentationRoot.SlideIdList != null) {
                foreach (SlideId slideId in PresentationRoot.SlideIdList.Elements<SlideId>()) {
                    OfficeXmlNode entry = OfficeXmlNode.FromSdk(slideId);
                    string? relId = entry.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (!string.IsNullOrEmpty(relId)) {
                        SlidePart slidePart = (SlidePart)SdkPresentationPart.GetPartById(relId!);
                        PowerPointSlide slide = TakePackageSlide(slidePart) ?? new PowerPointSlide(slidePart, this);
                        slide.RememberSlideId(entry);
                        LoadedSlides.Add(slide);
                    }
                }
            }
        }

        private static string ReserveSlideRelationshipId(HashSet<string> existingRelationships, ref long nextId) {
            string slideRelId;
            do {
                slideRelId = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
            } while (!existingRelationships.Add(slideRelId));

            return slideRelId;
        }
    }
}
