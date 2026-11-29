using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string FooterSlotUri = "urn:officeimo:powerpoint:footer-slot:1";
        private bool _footerDefinitionsLoaded;

        private bool _authoredFooterDefinitions;

        internal void MarkFooterDefinitionsEdited() => _authoredFooterDefinitions = true;

        /// <summary>Creates an unattached native text body owned by this package, without adding a slide.</summary>
        internal PowerPointLayoutNativeText CreateFooterTextBody() => CreateFooterTextBody(PresentationPartRef, default);

        private static PowerPointLayoutNativeText CreateFooterTextBody(PowerPointPartRef owner, OfficeXmlNode stored) {
            if (!owner.IsSdk && owner.Root.Tree is { } source) {
                const int p = OfficeXmlNamespaces.PresentationML;
                const int a = OfficeXmlNamespaces.DrawingML;
                OfficeXmlTree tree = OfficeXmlTree.Create(source.Namespaces, p, "sp", 12);
                var shape = new OfficeXmlNode(tree, tree.Root);
                OfficeXmlNode nonVisual = shape.AppendNew(p, "nvSpPr");
                OfficeXmlNode properties = nonVisual.AppendNew(p, "cNvPr");
                properties.SetUInt32Attribute("id", 0);
                properties.SetAttribute("name", "Footer");
                nonVisual.AppendNew(p, "cNvSpPr").SetBooleanAttribute("txBox", true);
                nonVisual.AppendNew(p, "nvPr");
                shape.AppendNew(p, "spPr");
                if (stored.Exists) {
                    int body = tree.ImportFragment(stored.Tree!, stored.Node);
                    tree.Append(tree.Root, body);
                } else {
                    OfficeXmlNode body = shape.AppendNew(p, "txBody");
                    body.AppendNew(a, "bodyPr");
                    body.AppendNew(a, "lstStyle");
                    body.AppendNew(a, "p");
                }
                return new PowerPointLayoutNativeText(new PowerPointTextBox(owner, tree, tree.Root));
            }

            var sdkShape = new Shape(
                new NonVisualShapeProperties(new NonVisualDrawingProperties { Id = 0U, Name = "Footer" },
                    new NonVisualShapeDrawingProperties { TextBox = true }, new ApplicationNonVisualDrawingProperties()),
                new ShapeProperties(), stored.Exists ? new TextBody(Encoding.UTF8.GetString(stored.OuterXml()))
                    : new TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph()));
            return new PowerPointLayoutNativeText(new PowerPointTextBox(sdkShape, (OpenXmlPartContainer)owner.SdkPart!));
        }

        /// <summary>Changes a deck slot and applies it to existing slides through the normal native footer renderer.</summary>
        internal void SetDeckFooter(OfficeAlignment alignment, PowerPointLayoutFooter footer) {
            EnsureFooterDefinitions();
            LayoutDeck.Footers[alignment] = footer;
            foreach (PowerPointSlide slide in Slides) {
                foreach (var box in slide.TextBoxes.Where(box => TryReadFooterSlot(box, out var slot, out bool deck)
                             && deck && slot == alignment).ToArray()) box.Remove();
                var context = new PowerPointLayoutContext(this, PowerPointLayoutTheme.From(slide.AuthoringTheme));
                PowerPointLayoutEngine.RenderNativeFooters(context, new PowerPointLayoutWriter(slide, context.Theme),
                    slide.NativeFooters, slide.SuppressFooterText, slide.SuppressFooterNumber, slide.NativeFooterColor);
            }
        }

        /// <summary>Recovers deck and slide slots from saved DrawingML, independently of editable shape names.</summary>
        internal void EnsureFooterDefinitions() {
            if (_footerDefinitionsLoaded) return;
            _footerDefinitionsLoaded = true;
            PowerPointPartRef presentation = PresentationPartRef;
            if (FooterExtension(presentation.Root.Child(OfficeXmlNamespaces.PresentationML, "extLst")).IsNone ||
                ReadFooterDefinitions(presentation, LayoutDeck.Footers).IsNone) return;
            foreach (PowerPointSlide slide in Slides) {
                OfficeXmlNode definitions = ReadFooterDefinitions(slide.PartRef, slide.NativeFooters);
                slide.SuppressFooterText = definitions.Attribute("omitText") == "1";
                slide.SuppressFooterNumber = definitions.Attribute("omitNumber") == "1";
                string? color = definitions.Attribute("textColor");
                slide.NativeFooterColor = color != null && OfficeColor.TryParse("#" + color, out var literal) ? literal.ToRgbHex() : null;
            }
        }

        internal static void SetFooterSlot(PowerPointTextBox box, OfficeAlignment alignment, bool deck) {
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(box.XmlElement, create: false);
            OfficeXmlNode list = drawing.GetOrAddChild(a, "extLst", ANonVisualDrawingPropsView.Order);
            foreach (OfficeXmlNode extension in list.Children(a, "ext").ToList()) {
                if (extension.Attribute("uri") == FooterSlotUri) extension.Remove();
            }
            OfficeXmlNode slot = list.AppendNew(a, "ext");
            slot.SetAttribute("uri", FooterSlotUri);
            OfficeXmlNode marker = slot.Append(slot.CreateElement(FooterNamespace, "footer", "imo"));
            marker.SetAttribute("alignment", alignment.ToString());
            marker.SetAttribute("scope", deck ? "deck" : "slide");
            box.OwnerPartRef.MarkEdited();
        }

        internal static bool TryReadFooterSlot(PowerPointTextBox box, out OfficeAlignment alignment, out bool deck) {
            alignment = OfficeAlignment.Left;
            deck = false;
            var marker = FooterMarker(box);
            if (!marker.Is(FooterNamespace, "footer") || !Enum.TryParse(marker.Attribute("alignment"), out alignment) ||
                alignment is not (OfficeAlignment.Left or OfficeAlignment.Center or OfficeAlignment.Right)) return false;
            string? scope = marker.Attribute("scope");
            deck = scope == "deck";
            return deck || scope == "slide";
        }
        private static OfficeXmlNode FooterMarker(PowerPointTextBox box) {
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(box.XmlElement, create: false);
            foreach (OfficeXmlNode extension in drawing.Child(a, "extLst").Children(a, "ext")) {
                if (extension.Attribute("uri") == FooterSlotUri) return extension.FirstChild;
            }
            return default;
        }
    }

    public partial class PowerPointSlide {
        internal Dictionary<OfficeAlignment, PowerPointLayoutFooter> NativeFooters { get; } = new();
        internal bool SuppressFooterText { get; set; }
        internal bool SuppressFooterNumber { get; set; }
        internal string? NativeFooterColor { get; set; }
    }
}
