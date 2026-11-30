using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const int FeatureDrawing = OfficeXmlNamespaces.DrawingML;
        private const int FeaturePresentation = OfficeXmlNamespaces.PresentationML;

        private List<string> DescribeTableMetadata() =>
            Slides.SelectMany((slide, slideIndex) => EnumerateSlideTables(slide)
                    .Select((table, tableIndex) => DescribeTableMetadata(slideIndex, tableIndex, table)))
                .Where(detail => detail != null).Select(detail => detail!)
                .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase).ToList();

        private static string? DescribeTableMetadata(int slideIndex, int tableIndex, OfficeXmlNode table) {
            const int drawing = FeatureDrawing;
            OfficeXmlNode properties = table.Child(drawing, "tblPr");
            string? styleId = properties.ChildText(drawing, "tableStyleId");
            int columnIds = CountTableIdentifiers(table.Child(drawing, "tblGrid").Children(drawing, "gridCol"), "colId");
            int rowIds = CountTableIdentifiers(table.Children(drawing, "tr"), "rowId");
            string flags = string.Join(", ", new[] { "firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol" }
                .Where(flag => properties.BooleanAttribute(flag) == true));
            if (string.IsNullOrWhiteSpace(styleId) && flags.Length == 0 && columnIds == 0 && rowIds == 0) return null;
            return $"slide {slideIndex + 1}, table {tableIndex + 1}: style={styleId ?? "(none)"}, flags={flags}, colIds={columnIds}, rowIds={rowIds}";
        }

        private static int CountTableIdentifiers(OfficeXmlNode.ChildList entries, string localName) {
            const string identifiers = "http://schemas.microsoft.com/office/drawing/2014/main";
            int count = 0;
            foreach (OfficeXmlNode entry in entries) {
                foreach (OfficeXmlNode extension in entry.Child(FeatureDrawing, "extLst").Children(FeatureDrawing, "ext")) {
                    if (extension.Child(identifiers, localName).Exists) count++;
                }
            }
            return count;
        }

        private static bool HasTransitionMarkup(PowerPointSlide slide) =>
            slide.Transition != PowerPointSlideTransition.None || slide.PartRef.Root.Child(FeaturePresentation, "transition").Exists;

        private static int CountTransitionAndActionSounds(PowerPointSlide slide) {
            OfficeXmlNode root = slide.PartRef.Root;
            return ReportDescendants(root.Child(FeaturePresentation, "transition"), FeaturePresentation, "snd").Count() +
                ReportDescendants(root, FeatureDrawing, "snd").Count(IsReportHyperlinkSound);
        }

        private static bool IsReportHyperlinkSound(OfficeXmlNode sound) {
            OfficeXmlNode parent = sound.Parent;
            while (parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) parent = parent.Parent;
            return parent.NamespaceId == FeatureDrawing && parent.LocalName is "hlinkClick" or "hlinkMouseOver" or "hlinkHover";
        }

        private static int CountSlideTextBoxes(PowerPointSlide slide) {
            int local = ReportDescendants(slide.PartRef.Root, FeaturePresentation, "sp")
                .Count(shape => shape.Child(FeaturePresentation, "txBody").Exists);
            return local + slide.GetInheritedShapesForExport().Sum(shape => {
                OfficeXmlNode node = shape.XmlElement;
                return (node.Is(FeaturePresentation, "sp") && HasVisibleText(node) ? 1 : 0) +
                    ReportDescendants(node, FeaturePresentation, "sp").Count(HasVisibleText);
            });
        }

        private static bool HasVisibleText(OfficeXmlNode element) =>
            !string.IsNullOrWhiteSpace(element.Child(FeaturePresentation, "txBody").InnerText);

        private static int CountSlideImages(PowerPointSlide slide) =>
            CountSlidePictures(slide, media: false) + CountSlideBackgroundImages(slide) + CountSlideShapeFillImages(slide);

        private static int CountSlideMedia(PowerPointSlide slide) => CountSlidePictures(slide, media: true);

        private static int CountSlidePictures(PowerPointSlide slide, bool media) {
            int local = ReportDescendants(slide.PartRef.Root, FeaturePresentation, "pic")
                .Count(picture => PowerPointMedia.ReadKind(picture).HasValue == media);
            return local + slide.GetInheritedShapesForExport().Sum(shape => {
                OfficeXmlNode node = shape.XmlElement;
                return (node.Is(FeaturePresentation, "pic") && PowerPointMedia.ReadKind(node).HasValue == media ? 1 : 0) +
                    ReportDescendants(node, FeaturePresentation, "pic").Count(picture => PowerPointMedia.ReadKind(picture).HasValue == media);
            });
        }

        private static int CountSlideBackgroundImages(PowerPointSlide slide) {
            PowerPointPartRef slidePart = slide.PartRef;
            PowerPointPartRef layout = slidePart.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            PowerPointPartRef master = layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            foreach (PowerPointPartRef part in new[] { slidePart, layout, master }) {
                OfficeXmlNode background = part.Root.Child(FeaturePresentation, "cSld").Child(FeaturePresentation, "bg");
                OfficeXmlNode properties = background.Child(FeaturePresentation, "bgPr");
                if (properties.FirstChild.Exists) return properties.Child(FeatureDrawing, "blipFill").Child(FeatureDrawing, "blip").Exists ? 1 : 0;
                if (background.Child(FeaturePresentation, "bgRef").Exists) break;
            }
            return 0;
        }

        private static int CountSlideShapeFillImages(PowerPointSlide slide) =>
            CountShapeFillImageElements(slide.PartRef.Root) +
            slide.GetInheritedShapesForExport().Sum(shape => CountShapeFillImageElements(shape.XmlElement));

        private static int CountShapeFillImageElements(OfficeXmlNode element) =>
            ReportDescendants(element, FeatureDrawing, "blipFill")
                .Count(fill => fill.Child(FeatureDrawing, "blip").Exists &&
                    fill.AncestorOrSelf(FeaturePresentation, "bgPr").IsNone);

        private static int CountSlideTables(PowerPointSlide slide) => EnumerateSlideTables(slide).Count();

        private static int CountSlideSmartArt(PowerPointSlide slide) =>
            ReportDescendants(slide.PartRef.Root, FeaturePresentation, "graphicFrame")
                .Count(frame => frame.Child(FeatureDrawing, "graphic").Child(FeatureDrawing, "graphicData")
                    .Child(OfficeXmlNamespaces.Diagram, "relIds").Exists);

        private static IEnumerable<OfficeXmlNode> EnumerateSlideTables(PowerPointSlide slide) =>
            ReportDescendants(slide.PartRef.Root, FeatureDrawing, "tbl").Concat(slide.GetInheritedShapesForExport()
                .SelectMany(shape => ReportDescendants(shape.XmlElement, FeatureDrawing, "tbl")));

        private static PowerPointPartRef NotesPartForReport(PowerPointSlide slide) =>
            slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);

        private List<string> DescribeRichNotesContent() {
            const string notesMasterRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster";
            List<string> details = Slides.SelectMany((slide, index) =>
                DescribeRichNotesContent(NotesPartForReport(slide).Root, $"slide {index + 1} notes")).ToList();
            details.AddRange(DescribeRichNotesContent(PresentationPartRef.RelatedPart(notesMasterRelationship).Root, "notes master"));
            return details;
        }

        private static IEnumerable<string> DescribeRichNotesContent(OfficeXmlNode notes, string scope) {
            if (notes.IsNone) yield break;
            int pictures = ReportDescendants(notes, FeaturePresentation, "pic").Count(picture => !PowerPointMedia.ReadKind(picture).HasValue);
            int fillImages = CountShapeFillImageElements(notes);
            int tables = ReportDescendants(notes, FeatureDrawing, "tbl").Count();
            OfficeXmlNode[] frames = ReportDescendants(notes, FeaturePresentation, "graphicFrame").ToArray();
            int charts = frames.Count(frame => FrameData(frame).Child(OfficeXmlNamespaces.Chart, "chart").Exists);
            int smartArt = frames.Count(frame => FrameData(frame).Child(OfficeXmlNamespaces.Diagram, "relIds").Exists);
            int text = ReportDescendants(notes, FeaturePresentation, "sp").Count(shape => HasVisibleText(shape) &&
                shape.Child(FeaturePresentation, "nvSpPr").Child(FeaturePresentation, "nvPr").Child(FeaturePresentation, "ph").IsNone);
            if (pictures > 0) yield return $"{scope}: {pictures} picture(s)";
            if (fillImages > 0) yield return $"{scope}: {fillImages} shape fill image(s)";
            if (tables > 0) yield return $"{scope}: {tables} table(s)";
            if (charts > 0) yield return $"{scope}: {charts} chart(s)";
            if (smartArt > 0) yield return $"{scope}: {smartArt} SmartArt diagram(s)";
            if (text > 0) yield return $"{scope}: {text} extra text shape(s)";
        }

        private static OfficeXmlNode FrameData(OfficeXmlNode frame) => frame.Child(FeatureDrawing, "graphic").Child(FeatureDrawing, "graphicData");
    }
}
