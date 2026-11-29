using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private static readonly HashSet<string> MediaPlaybackTimingNames = new(StringComparer.Ordinal) {
            "audio", "cMediaNode", "cTn", "childTnLst", "cond", "par", "spTgt", "stCondLst", "tgtEl", "tnLst", "video"
        };

        private static int CountTypedTimelineActions(PowerPointSlide slide) {
            OfficeXmlNode timing = slide.PartRef.Root.Child(FeaturePresentation, "timing");
            int count = 0;
            for (OfficeXmlNode node = timing.FirstChild; node.Exists;
                 node = NextFeatureElement(node, timing, descend: !node.IsExtensionMarkup())) {
                string name = node.LocalName;
                if (name is ("animMotion" or "animRot" or "cmd") && node.Is(FeaturePresentation, name)) count++;
            }
            return count;
        }

        private List<string> DescribeAdvancedTimingMarkup() =>
            Slides.SelectMany((slide, index) => DescribeAdvancedTimingMarkup(slide, index + 1)).ToList();

        private static IEnumerable<string> DescribeAdvancedTimingMarkup(PowerPointSlide slide, int number) {
            PowerPointPartRef slidePart = slide.PartRef;
            OfficeXmlNode timing = slidePart.Root.Child(FeaturePresentation, "timing");
            PowerPointPartRef layout = slidePart.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            PowerPointPartRef master = layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            var mediaIds = new Lazy<HashSet<string>>(() => GetSlideMediaShapeIds(slide));
            if (timing.Exists && !slide.HasOnlyClassicAnimationTiming() &&
                TryDescribeAdvancedTiming(timing, mediaIds.Value, number, "slide", out string? slideDetails)) {
                yield return slideDetails!;
            }
            if (TryDescribePartTiming(layout, mediaIds, number, "layout", out string? layoutDetails)) yield return layoutDetails!;
            if (TryDescribePartTiming(master, mediaIds, number, "master", out string? masterDetails)) yield return masterDetails!;
        }

        private static bool TryDescribePartTiming(PowerPointPartRef part, Lazy<HashSet<string>> mediaIds, int number, string scope, out string? details) {
            OfficeXmlNode timing = part.Root.Child(FeaturePresentation, "timing");
            details = null;
            return timing.Exists && TryDescribeAdvancedTiming(timing, mediaIds.Value, number, scope, out details);
        }

        private static bool TryDescribeAdvancedTiming(OfficeXmlNode timing, HashSet<string> mediaIds, int number, string scope, out string? details) {
            int count = 0;
            bool hasMediaTarget = false;
            bool onlyMediaPlayback = mediaIds.Count != 0;
            for (OfficeXmlNode node = timing.FirstChild; node.Exists; node = NextFeatureElement(node, timing)) {
                count++;
                if (!onlyMediaPlayback) continue;
                if (!MediaPlaybackTimingNames.Contains(node.LocalName) || !node.Is(FeaturePresentation, node.LocalName)) {
                    onlyMediaPlayback = false;
                } else if (node.LocalName == "spTgt") {
                    hasMediaTarget = true;
                    string? id = node.Attribute("spid");
                    onlyMediaPlayback = id != null && mediaIds.Contains(id)
                        && node.AncestorOrSelf(FeaturePresentation, "cMediaNode").Exists
                        && (node.AncestorOrSelf(FeaturePresentation, "audio").Exists ||
                            node.AncestorOrSelf(FeaturePresentation, "video").Exists);
                }
            }
            details = onlyMediaPlayback && hasMediaTarget ? null : $"slide {number} {scope}: {count} timing descendant(s)";
            return details != null;
        }

        private static OfficeXmlNode NextFeatureElement(OfficeXmlNode node, OfficeXmlNode timing, bool descend = true) {
            if (descend && node.FirstChild.Exists) return node.FirstChild;
            for (; node.Exists && node != timing; node = node.Parent) {
                if (node.NextSibling.Exists) return node.NextSibling;
            }
            return default;
        }

        private static HashSet<string> GetSlideMediaShapeIds(PowerPointSlide slide) {
            var pictures = slide.PartRef.Root.ContentDescendants(FeaturePresentation, "pic").Concat(
                slide.GetInheritedShapesForExport().SelectMany(shape => EnumerateShapePictures(shape.XmlElement)));
            var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode picture in pictures) {
                if (PowerPointMedia.ReadKind(picture) == null) continue;
                uint? id = picture.Child(FeaturePresentation, "nvPicPr").Child(FeaturePresentation, "cNvPr").UInt32Attribute("id");
                if (id.HasValue) ids.Add(id.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            return ids;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateShapePictures(OfficeXmlNode node) {
            if (node.Is(FeaturePresentation, "pic")) yield return node;
            foreach (OfficeXmlNode picture in node.ContentDescendants(FeaturePresentation, "pic")) yield return picture;
        }
    }
}
