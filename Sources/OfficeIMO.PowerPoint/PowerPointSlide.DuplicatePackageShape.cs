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
            if (shape is PowerPointChart or PowerPointEmbeddedObject) {
                if (OwnerDocument is not { CanEditPackage: true }) throw new InvalidOperationException("The presentation cannot be edited.");
                string payload = DrawingPayloadReference(original).Attribute(OfficeXmlNamespaces.Relationships, "id")
                    ?? throw new InvalidDataException("The drawing payload relationship is missing.");
                if (!part.TryGetRelationship(payload, out PowerPointRelationship target) || !target.IsExternal && target.TargetPart.IsNone) {
                    throw new InvalidDataException("The drawing payload and its relationships could not be copied.");
                }
            }

            OfficeXmlTree tree = original.Tree!;
            OfficeXmlNode clone = new(tree, tree.ImportFragment(tree, original.Node));
            List<OfficeXmlNode> oleFrames = EmbeddedObjectFrames(clone);
            // A picture in the VML drawing belongs to the source's shape there, so the duplicate stores its own.
            List<PowerPointImage?> vmlPreviews = EmbeddedObjectFrames(original).Select(frame =>
                PowerPointOleMarkup.Find(frame).Child(OfficeXmlNamespaces.PresentationML, "pic").IsNone
                && WrapSlideShape(frame, part) is PowerPointEmbeddedObject { PreviewPicture: { } picture } ? picture : null).ToList();
            foreach (OfficeXmlNode frame in oleFrames) PowerPointOleMarkup.FindForEdit(frame);
            PowerPointShape duplicate = WrapSlideShape(clone, part)
                ?? throw new InvalidOperationException("Duplicated shape type is not supported.");

            // Adding missing nonvisual properties must not change the reserved drawing ID range.
            List<OfficeXmlNode> nodes = ShapeNodesToRenumber(clone).ToList();
            List<List<OfficeXmlNode>> inner = InnerDrawingProperties(clone, nodes);
            uint nextId = AllocateShapeIds(nodes.Count + inner.Count + vmlPreviews.Count(preview => preview != null));
            var renumbered = new Dictionary<string, uint>(StringComparer.Ordinal);
            for (int position = 0; position < nodes.Count; position++, nextId++) {
                OfficeXmlNode node = nodes[position];
                OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(node, create: false);
                string baseName = position == 0 ? GetDuplicateBaseName(shape) : GroupMemberBaseName(node, drawing);
                if (drawing.IsNone) drawing = PowerPointShape.NonVisualDrawingElement(node, create: true);
                if (!drawing.IsNone) Renumber(drawing, nextId, GenerateUniqueName(string.IsNullOrWhiteSpace(baseName) ? "Shape" : baseName));
            }
            foreach (List<OfficeXmlNode> same in inner) {
                string name = GenerateUniqueName(same[0].Attribute("name") is { Length: > 0 } known ? known : "Shape");
                foreach (OfficeXmlNode drawing in same) Renumber(drawing, nextId, name);
                nextId++;
            }
            FollowCopiedShapes(clone, renumbered);

            if (shifted) duplicate.SetPosition(left, top);

            OwnerDocument?.CopyObjectParts(part, clone);
            // A copied spid would name the source's VML shape, which the duplicate does not have.
            foreach (OfficeXmlNode frame in oleFrames) PowerPointOleMarkup.Find(frame).RemoveAttribute("spid");

            parent.InsertBefore(clone, original.NextNode());
            part.MarkEdited();
            ShapeList.Insert(index + 1, duplicate);
            OwnerDocument?.CopyTextFitting(new[] { shape }, new[] { duplicate });
            for (int item = 0; item < vmlPreviews.Count; item++) {
                if (vmlPreviews[item] is not { } preview) continue;
                if (preview.ToBytes() is { Length: > 0 } image && preview.ContentType is { } contentType && WrapSlideShape(oleFrames[item], part) is PowerPointEmbeddedObject copy)
                    copy.SetPreview(image, contentType, Path.GetExtension(preview.GetImagePartRef().Name), preview.Crop, nextId);
                nextId++;
            }
            return duplicate;

            void Renumber(OfficeXmlNode drawing, uint id, string name) {
                if (drawing.Attribute("id") is { } old && !renumbered.ContainsKey(old)) renumbered[old] = id;
                drawing.SetUInt32Attribute("id", id);
                drawing.SetAttribute("name", name);
            }
        }

        private static List<OfficeXmlNode> EmbeddedObjectFrames(OfficeXmlNode shape) =>
            PowerPointDocument.SelfAndDescendants(shape).Where(node => node.Is(OfficeXmlNamespaces.PresentationML, "graphicFrame") && PowerPointOleMarkup.Find(node).Exists).ToList();

        // The drawing properties below the numbered shapes: pictures of embedded objects and alternate content, whose branches
        // repeat the ids of one shape.
        private static List<List<OfficeXmlNode>> InnerDrawingProperties(OfficeXmlNode clone, List<OfficeXmlNode> nodes) {
            var numbered = new HashSet<OfficeXmlNode>(nodes.Select(node => PowerPointShape.NonVisualDrawingElement(node, create: false)));
            return PowerPointDocument.SelfAndDescendants(clone, extensions: false).Where(node => node.LocalName == "cNvPr" && !numbered.Contains(node))
                .GroupBy(node => (Owner: nodes.Last(shape => node.IsInside(shape)), Id: node.Attribute("id"))).Select(same => same.ToList()).ToList();
        }

        // Connectors stay attached to the shapes copied with them, and creation ids name one shape.
        private static void FollowCopiedShapes(OfficeXmlNode clone, Dictionary<string, uint> renumbered) {
            var created = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode node in PowerPointDocument.SelfAndDescendants(clone)) {
                if (node.Is(OfficeXmlNamespaces.DrawingML, "stCxn") || node.Is(OfficeXmlNamespaces.DrawingML, "endCxn")) {
                    if (node.Attribute("id") is { } target && renumbered.TryGetValue(target, out uint id)) node.SetUInt32Attribute("id", id);
                } else if (node.LocalName == "creationId" && node.Attribute("id") is { } creation) {
                    if (!created.TryGetValue(creation, out string? fresh)) created[creation] = fresh = Guid.NewGuid().ToString("B").ToUpperInvariant();
                    node.SetAttribute("id", fresh);
                }
            }
        }

        internal uint AllocateOlePictureId() {
            EnsureShapeIdsResolved();
            return AllocateShapeIds(1);
        }

        private static OfficeXmlNode DrawingPayloadReference(OfficeXmlNode frame) {
            OfficeXmlNode data = frame.Child(OfficeXmlNamespaces.DrawingML, "graphic").Child(OfficeXmlNamespaces.DrawingML, "graphicData");
            OfficeXmlNode chart = data.Child(OfficeXmlNamespaces.Chart, "chart");
            if (chart.IsNone) chart = data.Child(PowerPointChart.Cx, "chart");
            return chart.Exists ? chart : PowerPointOleMarkup.FindIn(data);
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
