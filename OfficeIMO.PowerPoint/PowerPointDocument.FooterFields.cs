using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using Ns = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string FooterTotalUri = "urn:officeimo:powerpoint:footer-total:1";

        /// <summary>Adds a real slide-number field and, optionally, a marked ordinary slide-count run.</summary>
        internal static void AddFooterNumber(PowerPointParagraph paragraph, bool includeTotal) {
            paragraph.AddField("1", "slidenum");
            if (!includeTotal) return;
            PowerPointTextRun run = paragraph.AddText(" / 1");
            OfficeXmlNode properties = run.EnsurePropertiesElement();
            OfficeXmlNode list = properties.GetOrAddChild(Ns.DrawingML, "extLst", ATextCharacterPropertiesView.Order);
            OfficeXmlNode extension = list.Append(list.CreateElement(Ns.DrawingML, "ext"));
            extension.SetAttribute("uri", FooterTotalUri);
            extension.Append(extension.CreateElement(FooterNamespace, "slideCount", "imo"));
            run.OwnerPartRef.MarkEdited();
        }

        /// <summary>Refreshes field caches from the final physical order, including reopened and appended decks.</summary>
        private void RefreshFooterFields() {
            IReadOnlyList<PowerPointSlide> slides = Slides;
            if (LayoutDeck.Footers.Count == 0 && !slides.Any(slide => slide.NativeFooters.Count != 0)) return;
            string count = " / " + slides.Count.ToString(CultureInfo.InvariantCulture);
            for (int index = 0; index < slides.Count; index++) {
                PowerPointPartRef part = slides[index].PartRef;
                OfficeXmlNode tree = part.Root.Child(Ns.PresentationML, "cSld").Child(Ns.PresentationML, "spTree");
                string number = (index + 1).ToString(CultureInfo.InvariantCulture);
                bool changed = false;
                foreach (OfficeXmlNode shape in tree.ContentDescendants(Ns.PresentationML, "sp")) {
                    if (!IsNumberFooter(shape)) continue;
                    foreach (OfficeXmlNode field in shape.ContentDescendants(Ns.DrawingML, "fld")) {
                        if (IsSlideNumberField(field)) changed |= RefreshFooterText(field, number);
                    }
                    foreach (OfficeXmlNode run in shape.ContentDescendants(Ns.DrawingML, "r")) {
                        if (IsFooterTotal(run)) changed |= RefreshFooterText(run, count);
                    }
                }
                if (changed) part.MarkEdited();
            }
        }

        private static bool IsNumberFooter(OfficeXmlNode shape) {
            OfficeXmlNode nonVisual = shape.Child(Ns.PresentationML, "nvSpPr");
            if (nonVisual.Child(Ns.PresentationML, "nvPr").Child(Ns.PresentationML, "ph").Attribute("type") == "sldNum") return true;
            foreach (OfficeXmlNode extension in nonVisual.Child(Ns.PresentationML, "cNvPr")
                .Child(Ns.DrawingML, "extLst").Children(Ns.DrawingML, "ext")) {
                if (extension.Attribute("uri") == FooterSlotUri) return true;
            }
            return false;
        }

        private static bool RefreshFooterText(OfficeXmlNode parent, string value) {
            OfficeXmlNode text = parent.Child(Ns.DrawingML, "t");
            if (text.Exists && text.InnerText == value) return false;
            if (text.IsNone) text = parent.InsertBefore(parent.CreateElement(Ns.DrawingML, "t"),
                PowerPointSlide.FindTerminalExtension(parent, Ns.DrawingML));
            text.SetInnerText(value);
            return true;
        }
    }
}
