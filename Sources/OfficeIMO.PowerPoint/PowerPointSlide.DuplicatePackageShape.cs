using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private PowerPointShape DuplicatePackageShape(PowerPointShape shape, int index, OfficeLength offsetX, OfficeLength offsetY) {
            if (!shape.TryGetPackageElement(out _, out _)) {
                throw new InvalidOperationException("The shape cannot be duplicated outside the presentation package.");
            }
            PowerPointPartRef part = PartRef;
            if (part.IsNone) throw new InvalidOperationException("The slide is no longer part of the presentation.");
            EnsureShapeIdsResolved();

            OfficeXmlNode original = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(original);
            if (!HasBoundedCopyDepth(original)) {
                throw new InvalidDataException("The shape exceeds the supported XML copy depth.");
            }

            bool shifted = offsetX != OfficeLength.Zero || offsetY != OfficeLength.Zero;
            OfficeLength left = shifted ? shape.Left + offsetX : default;
            OfficeLength top = shifted ? shape.Top + offsetY : default;
            bool chart = shape is PowerPointChart;
            bool ole = shape is PowerPointEmbeddedObject;
            OfficeXmlNode originalPayload = DrawingPayloadReference(original, chart, ole);
            Func<string>? attachPayload = null;
            if (chart || ole) {
                if (OwnerDocument is not { CanEditPackage: true } document) {
                    throw new InvalidOperationException("The presentation cannot be edited.");
                }
                string oldId = originalPayload.Attribute(OfficeXmlNamespaces.Relationships, "id")
                    ?? throw new InvalidDataException("The drawing payload relationship is missing.");
                attachPayload = document.PlanDuplicatedDrawingPayload(part, oldId, chart)
                    ?? throw new InvalidDataException("The drawing payload and its relationships could not be copied.");
            }
            OfficeXmlNode preview = ole ? originalPayload.Child(OfficeXmlNamespaces.PresentationML, "pic") : default;
            // A picture in the VML drawing belongs to the source's shape there, so the duplicate stores its own.
            PowerPointImage? vmlPreview = ole && preview.IsNone ? ((PowerPointEmbeddedObject)shape).PreviewPicture : null;
            byte[]? vmlImage = vmlPreview?.ToBytes();
            uint firstId = AllocateShapeIds(ShapeNodesToRenumber(original).Count() + (preview.Exists || vmlImage is { Length: > 0 } ? 1 : 0));

            OfficeXmlTree tree = original.Tree!;
            OfficeXmlNode clone = new(tree, tree.ImportFragment(tree, original.Node));
            if (ole) PowerPointOleMarkup.FindForEdit(clone);
            PowerPointShape duplicate = WrapSlideShape(clone, part)
                ?? throw new InvalidOperationException("Duplicated shape type is not supported.");
            // Adding missing nonvisual properties must not change the reserved drawing ID range.
            List<OfficeXmlNode> nodes = ShapeNodesToRenumber(clone).ToList();
            OfficeXmlNode copiedPayload = DrawingPayloadReference(clone, chart, ole);
            if (preview.Exists) nodes.Add(copiedPayload.Child(OfficeXmlNamespaces.PresentationML, "pic"));
            for (int position = 0; position < nodes.Count; position++) {
                OfficeXmlNode node = nodes[position];
                OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(node, create: false);
                string baseName = position == 0 ? GetDuplicateBaseName(shape) : GroupMemberBaseName(node, drawing);
                if (drawing.IsNone) drawing = PowerPointShape.NonVisualDrawingElement(node, create: true);
                if (drawing.IsNone) continue;
                drawing.SetUInt32Attribute("id", firstId + (uint)position);
                drawing.SetAttribute("name", GenerateUniqueName(string.IsNullOrWhiteSpace(baseName) ? "Shape" : baseName));
            }

            if (shifted) duplicate.SetPosition(left, top);

            if (attachPayload != null) {
                copiedPayload.SetAttribute(OfficeXmlNamespaces.Relationships, "id", attachPayload());
                // A copied spid would name the source's VML shape, which the duplicate does not have.
                if (ole) copiedPayload.RemoveAttribute("spid");
            }

            // A copied diagram is edited on its own, so it cannot share its parts with the original.
            foreach (OfficeXmlNode ids in clone.ContentDescendants(OfficeXmlNamespaces.Diagram, "relIds").ToList()) OwnerDocument?.CopyDiagramParts(part, ids);

            parent.InsertBefore(clone, original.NextNode());
            part.MarkEdited();
            ShapeList.Insert(index + 1, duplicate);
            OwnerDocument?.CopyTextFitting(new[] { shape }, new[] { duplicate });
            if (vmlImage is { Length: > 0 } && vmlPreview!.ContentType is { } contentType && duplicate is PowerPointEmbeddedObject copy)
                copy.SetPreview(vmlImage, contentType, Path.GetExtension(vmlPreview.GetImagePartRef().Name), vmlPreview.Crop, firstId + (uint)nodes.Count);
            return duplicate;
        }

        internal uint AllocateOlePictureId() {
            EnsureShapeIdsResolved();
            return AllocateShapeIds(1);
        }

        private static OfficeXmlNode DrawingPayloadReference(OfficeXmlNode frame, bool chart, bool ole) {
            if (!chart && !ole) return default;
            OfficeXmlNode data = frame.Child(OfficeXmlNamespaces.DrawingML, "graphic").Child(OfficeXmlNamespaces.DrawingML, "graphicData");
            return chart ? data.Child(OfficeXmlNamespaces.Chart, "chart") : PowerPointOleMarkup.FindIn(data);
        }

        private static IEnumerable<OfficeXmlNode> ShapeNodesToRenumber(OfficeXmlNode clone) {
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(clone);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                // Every direct child of a group reserves an ID before its element type is checked.
                yield return node;
                if (!node.Is(OfficeXmlNamespaces.PresentationML, "grpSp")) continue;
                for (OfficeXmlNode child = node.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
            }
        }

        private static string GroupMemberBaseName(OfficeXmlNode node, OfficeXmlNode drawing) {
            if (drawing.Attribute("name") is { } name) return name;
            if (node.NamespaceId != OfficeXmlNamespaces.PresentationML) return "Shape";
            return node.LocalName switch {
                "cxnSp" => "Connector",
                "pic" => "Picture",
                "graphicFrame" => GraphicFrameBaseName(node),
                "grpSp" => "Group",
                _ => "Shape"
            };
        }

        private static string GraphicFrameBaseName(OfficeXmlNode frame) {
            OfficeXmlNode data = frame.Child(OfficeXmlNamespaces.DrawingML, "graphic").Child(OfficeXmlNamespaces.DrawingML, "graphicData");
            if (data.Child(OfficeXmlNamespaces.DrawingML, "tbl").Exists) return "Table";
            return data.Child(OfficeXmlNamespaces.Chart, "chart").Exists ? "Chart" : "GraphicFrame";
        }

        // The shared clone helper recursively copies the preserved markup, including extension payloads.
        private static bool HasBoundedCopyDepth(OfficeXmlNode root) {
            var pending = new Stack<(OfficeXmlNode Node, int Depth)>();
            pending.Push((root, 1));
            while (pending.Count > 0) {
                (OfficeXmlNode node, int depth) = pending.Pop();
                if (depth > MaxPartCloneDepth) return false;
                for (OfficeXmlNode child = node.FirstChild; child.Exists; child = child.NextSibling) pending.Push((child, depth + 1));
            }
            return true;
        }
    }
}
