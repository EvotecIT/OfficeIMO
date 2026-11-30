using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using D = DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        internal static string? Attribute(this OfficeXmlNode element, string namespaceUri, string localName) {
            if (element.Tree is { } tree) return tree.GetAttribute(element.Node, tree.Namespaces.GetId(namespaceUri), localName);
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (attribute.NamespaceUri == namespaceUri && attribute.LocalName == localName) return attribute.Value;
            }
            return null;
        }

        internal static bool IsSdkUnknownElement(this OfficeXmlNode element) => element.SdkElement is OpenXmlUnknownElement;

        internal static string? LookupNamespace(this OfficeXmlNode element, string prefix) {
            if (element.Tree is { } tree) return tree.LookupNamespace(element.Node, prefix);
            return (element.SdkElement as OpenXmlElement)?.LookupNamespace(prefix);
        }

        internal static void SetAttribute(this OfficeXmlNode element, string namespaceUri, string localName, string? value, string prefix) {
            if (element.Tree is { } tree) {
                element.SetAttribute(tree.Namespaces.GetId(namespaceUri), localName, value);
            } else if (element.SdkElement is OpenXmlElement sdk) {
                if (value != null) sdk.SetAttribute(new OpenXmlAttribute(prefix, localName, namespaceUri, value));
                else if (sdk.HasAttributes) sdk.RemoveAttribute(localName, namespaceUri);
            } else {
                throw new InvalidOperationException("There is no element to set the attribute on.");
            }
        }

        // Thumbnail extracted from Assets/PowerPointTemplates/PowerPointBlank.pptx (docProps/thumbnail.jpeg)
        internal static readonly Lazy<byte[]> TableStylesBytes =
            new(() => LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.tableStyles.xml"));

        internal static void CreateTableStylesPart(PresentationPart presentationPart) {
            TableStylesPart tableStylesPart = presentationPart.TableStylesPart ?? presentationPart.AddNewPart<TableStylesPart>();

            if (tableStylesPart.TableStyleList == null) {
                using var stream = new MemoryStream(TableStylesBytes.Value);
                tableStylesPart.FeedData(stream);
            }
        }

        private static Ap.Properties EnsureApplicationProperties(PresentationDocument presentationDocument) {
            Ap.Properties properties = GetSdkApplicationProperties(presentationDocument);
            properties.TotalTime ??= new Ap.TotalTime() { Text = "0" };
            properties.Application ??= new Ap.Application() { Text = "Microsoft Office PowerPoint" };
            properties.PresentationFormat ??= new Ap.PresentationFormat() { Text = "Widescreen" };
            properties.Slides ??= new Ap.Slides() { Text = "1" };
            properties.Notes ??= new Ap.Notes() { Text = "0" };
            properties.HiddenSlides ??= new Ap.HiddenSlides() { Text = "0" };
            return properties;
        }

        private static Ap.Properties GetSdkApplicationProperties(PresentationDocument document) {
            ExtendedFilePropertiesPart part = document.ExtendedFilePropertiesPart ?? document.AddExtendedFilePropertiesPart();
            return part.Properties ??= new Ap.Properties();
        }

        internal static void UpdateDocumentProperties(PresentationPart presentationPart, long maximumSlideXmlCharacters) {
            if (presentationPart.OpenXmlPackage is not PresentationDocument presentationDocument) {
                return;
            }

            Ap.Properties properties = EnsureApplicationProperties(presentationDocument);
            int slideCount = 0;
            int hiddenCount = 0;
            SlideIdList? slideIdList = presentationPart.Presentation?.SlideIdList;
            if (slideIdList != null) {
                foreach (SlideId slideId in slideIdList.Elements<SlideId>()) {
                    slideCount++;
                    if (IsHiddenSlide(presentationPart, slideId, maximumSlideXmlCharacters)) hiddenCount++;
                }
            }
            int notesCount = 0;
            foreach (SlidePart slidePart in presentationPart.SlideParts) {
                if (slidePart.NotesSlidePart != null) notesCount++;
            }
            properties.Slides!.Text = slideCount.ToString(CultureInfo.InvariantCulture);
            properties.Notes!.Text = notesCount.ToString(CultureInfo.InvariantCulture);
            properties.HiddenSlides!.Text = hiddenCount.ToString(CultureInfo.InvariantCulture);
            properties.PresentationFormat!.Text = GetPresentationFormat(presentationPart.Presentation?.SlideSize);

            presentationDocument.PackageProperties.Modified = DateTime.UtcNow;
        }

        private static bool IsHiddenSlide(PresentationPart presentationPart, SlideId slideId, long maximumSlideXmlCharacters) {
            string? relationshipId = slideId.RelationshipId?.Value;
            if (relationshipId is { Length: > 0 } &&
                presentationPart.TryGetPartById(relationshipId, out OpenXmlPart? part) &&
                part is SlidePart slidePart) {
                bool? show;
                if (slidePart.IsRootElementLoaded) {
                    show = slidePart.Slide?.Show?.Value;
                } else {
                    using Stream stream = slidePart.GetStream(FileMode.Open,
                        FileAccess.Read);
                    show = PowerPointXmlReader.ReadSlideShow(stream, maximumSlideXmlCharacters);
                }
                if (show.HasValue) return !show.Value;
            }

            string? legacyShowValue = null;
            if (slideId.HasAttributes) {
                foreach (OpenXmlAttribute attribute in slideId.ExtendedAttributes) {
                    if (attribute.LocalName == "show" && string.IsNullOrEmpty(attribute.NamespaceUri)) {
                        legacyShowValue = attribute.Value;
                        break;
                    }
                }
            }
            if (string.IsNullOrEmpty(legacyShowValue)) {
                return false;
            }

            return string.Equals(legacyShowValue, "0", StringComparison.Ordinal) ||
                   string.Equals(legacyShowValue, "false", StringComparison.OrdinalIgnoreCase);
        }

        private static string GetPresentationFormat(SlideSize? slideSize) {
            SlideSizeValues? type = slideSize?.Type?.Value;
            if (type == SlideSizeValues.Screen4x3) {
                return "Standard";
            }

            if (type == SlideSizeValues.Custom) {
                return "Custom";
            }

            if (type == SlideSizeValues.Screen16x9 || type == SlideSizeValues.Screen16x10) {
                return "Widescreen";
            }

            return "Widescreen";
        }
    }
}
