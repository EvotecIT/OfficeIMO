using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Specifies the available options for how text should wrap around an image.
    /// </summary>
    public enum WordImageTextWrapping {
        /// <summary>No wrapping is applied and the image is placed inline with the surrounding text.</summary>
        InLineWithText,
        /// <summary>Wrap text around the image using a square boundary.</summary>
        Square,
        /// <summary>Wrap text tightly around the outline of the image.</summary>
        Tight,
        /// <summary>Allow text to flow through transparent regions of the image.</summary>
        Through,
        /// <summary>Place text above and below the image leaving the sides clear.</summary>
        TopAndBottom,
        /// <summary>Position the image behind the text.</summary>
        BehindText,
        /// <summary>Position the image in front of the text.</summary>
        InFrontOfText,
    }

    /// <summary>Reads and edits DrawingML text wrapping shared by pictures and text boxes.</summary>
    internal static class WordWrapTextImage {
        private const int Wp = WordXml.Wp;
        private static readonly string[] wrapElements = { "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom", "wrapNone" };

        internal static WordImageTextWrapping? Read(OfficeXmlNode drawing) {
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            if (anchor.IsNone) return drawing.Child(Wp, "inline").IsNone ? null : WordImageTextWrapping.InLineWithText;
            for (int kind = 0; kind < wrapElements.Length - 1; kind++) {
                if (!anchor.Child(Wp, wrapElements[kind]).IsNone) return (WordImageTextWrapping)(kind + 1);
            }
            if (anchor.Child(Wp, "wrapNone").IsNone) return null;
            return WordXml.ParseBoolean(anchor.Attribute("behindDoc")) switch {
                true => WordImageTextWrapping.BehindText,
                false => WordImageTextWrapping.InFrontOfText,
                _ => null
            };
        }

        internal static void Write(OfficeXmlNode drawing, WordImageTextWrapping? mode, bool nullAllowedOnInline) {
            if (drawing.IsNone) return;
            OfficeXmlNode anchor = drawing.Child(Wp, "anchor");
            OfficeXmlNode inline = drawing.Child(Wp, "inline");
            if (mode == null && anchor.IsNone && nullAllowedOnInline) return;
            if (!mode.HasValue) throw new ArgumentNullException(nameof(mode));
            if (mode == Read(drawing)) return;

            if (mode == WordImageTextWrapping.InLineWithText && !anchor.IsNone) {
                ReplaceFrame(drawing, anchor, ConvertToInline(anchor));
            } else if (anchor.IsNone && !inline.IsNone) {
                ReplaceFrame(drawing, inline, ConvertToAnchor(inline, mode.Value));
            } else if (!anchor.IsNone) {
                OfficeXmlNode replacement = CreateWrap(anchor, mode.Value);
                OfficeXmlNode extent = anchor.Child(Wp, "effectExtent");
                if (extent.IsNone) extent = anchor.Child(Wp, "extent");
                if (extent.IsNone) throw new InvalidOperationException("Extent is missing. Weird. Shouldn't happen.");
                foreach (string name in wrapElements) anchor.RemoveChildren(Wp, name);
                anchor.InsertBefore(replacement, extent.NextSibling);
                anchor.SetAttribute("behindDoc", mode == WordImageTextWrapping.BehindText ? "1" : "0");
            }
        }

        internal static void AppendWrap(OfficeXmlNode anchor, WordImageTextWrapping mode) {
            WordParagraph.InsertBeforeTerminalExtension(anchor, CreateWrap(anchor, mode));
            anchor.SetAttribute("behindDoc", mode == WordImageTextWrapping.BehindText ? "1" : "0");
        }

        private static OfficeXmlNode CreateWrap(OfficeXmlNode owner, WordImageTextWrapping mode) {
            string name = mode switch {
                WordImageTextWrapping.Square => "wrapSquare",
                WordImageTextWrapping.Tight => "wrapTight",
                WordImageTextWrapping.Through => "wrapThrough",
                WordImageTextWrapping.TopAndBottom => "wrapTopAndBottom",
                WordImageTextWrapping.BehindText or WordImageTextWrapping.InFrontOfText => "wrapNone",
                _ => throw new InvalidOperationException("WrapTextImage: " + mode + " not supported yet.")
            };
            OfficeXmlNode wrap = owner.CreateElement(Wp, name);
            if (mode is WordImageTextWrapping.Square or WordImageTextWrapping.Through or WordImageTextWrapping.Tight)
                wrap.SetAttribute("wrapText", "bothSides");
            if (mode is WordImageTextWrapping.Through or WordImageTextWrapping.Tight) {
                OfficeXmlNode polygon = Add(wrap, Wp, "wrapPolygon");
                polygon.SetAttribute("edited", "0");
                Point(polygon, "start", "0", "0");
                Point(polygon, "lineTo", "0", "21384");
                Point(polygon, "lineTo", "21384", "21384");
                Point(polygon, "lineTo", "21384", "0");
                Point(polygon, "lineTo", "0", "0");
            }
            return wrap;
        }

        internal static OfficeXmlNode ConvertToAnchor(OfficeXmlNode inline, WordImageTextWrapping wrap) {
            OfficeXmlNode anchor = inline.Parent.CreateElement(Wp, "anchor");
            anchor.DeclareNamespace("wp14", WordXml.Wp14);
            anchor.DeclareNamespace("wp", inline.NamespaceUri);
            SetDistances(anchor, "91440", "114300");
            anchor.SetAttribute("simplePos", "0");
            anchor.SetAttribute("relativeHeight", "251659264");
            anchor.SetAttribute("behindDoc", "0");
            anchor.SetAttribute("locked", "0");
            anchor.SetAttribute("layoutInCell", "1");
            anchor.SetAttribute("allowOverlap", "1");
            WordXmlNodes.SetAttribute(anchor, "wp14", WordXml.Wp14, "editId", "39C62DE8");
            WordXmlNodes.SetAttribute(anchor, "wp14", WordXml.Wp14, "anchorId", "3E379294");

            Point(anchor, "simplePos", "0", "0");
            Position(anchor, "positionH", "page", "align", "center");
            Position(anchor, "positionV", "page", "posOffset", "182880");
            CopyFrameExtents(anchor, inline);
            AppendWrap(anchor, wrap);
            CopyFrameContent(anchor, inline);

            AddRelativeSize(anchor, "sizeRelH", "pctWidth", "58500");
            AddRelativeSize(anchor, "sizeRelV", "pctHeight", "20000");
            return anchor;
        }

        private static OfficeXmlNode ConvertToInline(OfficeXmlNode anchor) {
            OfficeXmlNode inline = anchor.Parent.CreateElement(Wp, "inline");
            SetDistances(inline, "0", "0");
            WordXmlNodes.SetAttribute(inline, "wp14", WordXml.Wp14, "anchorId", "29D0141D");
            WordXmlNodes.SetAttribute(inline, "wp14", WordXml.Wp14, "editId", "5A52866D");
            CopyFrameExtents(inline, anchor);
            CopyFrameContent(inline, anchor);
            return inline;
        }

        private static void ReplaceFrame(OfficeXmlNode drawing, OfficeXmlNode old, OfficeXmlNode replacement) {
            OfficeXmlNode extension = old.LastChild;
            if (extension.LocalName == "extLst") replacement.Append(extension.Clone());
            replacement = drawing.InsertBefore(replacement, old);
            OfficeXmlNode graphic = old.Child(WordXml.A, "graphic");
            if (!graphic.IsNone) {
                OfficeXmlNode copied = replacement.Child(WordXml.A, "graphic");
                graphic.Remove();
                replacement.InsertBefore(graphic, copied);
                copied.Remove();
            }
            old.Remove();
        }

        private static void CopyFrameExtents(OfficeXmlNode target, OfficeXmlNode source) {
            OfficeXmlNode extent = source.Child(Wp, "extent");
            if (!extent.IsNone) target.Append(extent.Clone());
            else {
                extent = Add(target, Wp, "extent");
                extent.SetAttribute("cx", "0");
                extent.SetAttribute("cy", "0");
            }
            CopyChild(target, source, Wp, "effectExtent");
        }

        private static void CopyFrameContent(OfficeXmlNode target, OfficeXmlNode source) {
            CopyChild(target, source, Wp, "docPr");
            CopyChild(target, source, Wp, "cNvGraphicFramePr");
            OfficeXmlNode graphic = source.Child(WordXml.A, "graphic");
            if (graphic.IsNone) Add(Add(target, WordXml.A, "graphic"), WordXml.A, "graphicData");
            else target.Append(graphic.Clone());
        }

        private static void CopyChild(OfficeXmlNode target, OfficeXmlNode source, int ns, string name) {
            OfficeXmlNode child = source.Child(ns, name);
            target.Append(child.IsNone ? target.CreateElement(ns, name) : child.Clone());
        }

        private static void SetDistances(OfficeXmlNode frame, string vertical, string horizontal) {
            frame.SetAttribute("distT", vertical);
            frame.SetAttribute("distB", vertical);
            frame.SetAttribute("distL", horizontal);
            frame.SetAttribute("distR", horizontal);
        }

        private static void Point(OfficeXmlNode parent, string name, string x, string y) {
            OfficeXmlNode point = Add(parent, Wp, name);
            point.SetAttribute("x", x);
            point.SetAttribute("y", y);
        }

        private static void Position(OfficeXmlNode parent, string name, string relative, string kind, string value) {
            OfficeXmlNode position = Add(parent, Wp, name);
            position.SetAttribute("relativeFrom", relative);
            Add(position, Wp, kind).SetInnerText(value);
        }

        private static void AddRelativeSize(OfficeXmlNode anchor, string name, string percentage, string value) {
            OfficeXmlNode size = anchor.Append(anchor.CreateElement(WordXml.Wp14, name, "wp14"));
            size.SetAttribute("relativeFrom", "margin");
            size.Append(size.CreateElement(WordXml.Wp14, percentage, "wp14")).SetInnerText(value);
        }

        private static OfficeXmlNode Add(OfficeXmlNode parent, int ns, string name) => parent.Append(parent.CreateElement(ns, name));
    }
}
