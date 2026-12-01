using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string FooterDefinitionsUri = "urn:officeimo:powerpoint:footer-definitions:1";
        private const string FooterNamespace = "urn:officeimo:powerpoint:footer:1";

        /// <summary>Stores the authored definition separately from its visible, possibly suppressed physical copies.</summary>
        private void PersistFooterDefinitions() {
            EnsureFooterDefinitions();
            IReadOnlyList<PowerPointSlide> slides = Slides;
            if (LayoutDeck.Footers.Count == 0 && !slides.Any(slide => slide.NativeFooters.Count != 0)) return;
            WriteFooterDefinitions(PresentationPartRef, LayoutDeck.Footers, persistEmpty: true);
            foreach (PowerPointSlide slide in slides) WriteFooterDefinitions(slide.PartRef, slide.NativeFooters,
                slide.SuppressFooterText, slide.SuppressFooterNumber, slide.NativeFooterColor, slide: slide);
        }

        private static void WriteFooterDefinitions(PowerPointPartRef owner, IReadOnlyDictionary<OfficeAlignment, PowerPointLayoutFooter> footers,
            bool omitText = false, bool omitNumber = false, string? color = null, bool persistEmpty = false, PowerPointSlide? slide = null) {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode root = owner.Root;
            if (root.IsNone) return;
            OfficeXmlNode list = root.Child(p, "extLst");
            OfficeXmlNode old = FooterExtension(list);
            if (!persistEmpty && footers.Count == 0 && !omitText && !omitNumber && color == null) {
                if (old.Exists) {
                    old.Remove();
                    owner.MarkEdited();
                }
                return;
            }
            if (list.IsNone) list = root.GetOrAddChild(p, "extLst", slide == null ? PPresentationView.Order : PSlideView.Order);
            OfficeXmlNode extension = list.CreateElement(p, "ext");
            extension.SetAttribute("uri", FooterDefinitionsUri);
            OfficeXmlNode definitions = extension.Append(extension.CreateElement(FooterNamespace, "footers", "imo"));
            if (omitText) definitions.SetAttribute("omitText", "1");
            if (omitNumber) definitions.SetAttribute("omitNumber", "1");
            if (color != null) definitions.SetAttribute("textColor", color);
            foreach (var item in footers.OrderBy(item => item.Key)) {
                OfficeXmlNode entry = definitions.Append(definitions.CreateElement(FooterNamespace, "footer", "imo"));
                entry.SetAttribute("alignment", item.Key.ToString());
                PowerPointTextBox box = item.Value.Definition.Box;
                OfficeXmlNode body = box.XmlElement.Child(p, "txBody").Clone();
                slide?.RehomeLayoutRelationships(body, box.OwnerPartRef);
                entry.Append(body);
            }
            list.InsertBefore(extension, old);
            if (old.Exists) old.Remove();
            owner.MarkEdited();
        }

        private OfficeXmlNode ReadFooterDefinitions(PowerPointPartRef owner, IDictionary<OfficeAlignment, PowerPointLayoutFooter> target) {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode definitions = FooterExtension(owner.Root.Child(p, "extLst")).FirstChild;
            if (!definitions.Is(FooterNamespace, "footers")) return default;
            foreach (OfficeXmlNode entry in definitions.Children()) {
                if (!entry.Is(FooterNamespace, "footer") ||
                    !Enum.TryParse(entry.Attribute("alignment"), out OfficeAlignment alignment) ||
                    alignment is not (OfficeAlignment.Left or OfficeAlignment.Center or OfficeAlignment.Right)) continue;
                OfficeXmlNode body = entry.Child(p, "txBody");
                if (body.Exists) target[alignment] = new PowerPointLayoutFooter(CreateFooterTextBody(owner, body));
            }
            return definitions;
        }

        private static OfficeXmlNode FooterExtension(OfficeXmlNode list) {
            foreach (OfficeXmlNode extension in list.Children(OfficeXmlNamespaces.PresentationML, "ext")) {
                if (extension.Attribute("uri") == FooterDefinitionsUri) return extension;
            }
            return default;
        }
    }
}
