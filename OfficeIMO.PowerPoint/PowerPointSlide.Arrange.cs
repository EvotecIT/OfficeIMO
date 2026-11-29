using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int MaxPartCloneDepth = 128;

        /// <summary>
        ///     Creates a duplicate of the provided shape and optionally offsets its position using exact document lengths.
        /// </summary>
        public PowerPointShape DuplicateShape(PowerPointShape shape, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (TryDuplicatePackageShape(shape, index, offsetX, offsetY) is { } packageShape) return packageShape;

            OpenXmlElement parent = shape.Element.Parent ?? throw new InvalidOperationException("Shape is not attached to a slide.");

            OpenXmlElement clone = shape.Element.CloneNode(true);
            UpdateNonVisualDrawingProperties(clone, GetDuplicateBaseName(shape));
            if (shape is PowerPointChart && clone is GraphicFrame duplicatedChartFrame) {
                RebindDuplicatedChart(duplicatedChartFrame);
            }
            if (shape is PowerPointOleObject
                && clone is GraphicFrame duplicatedOleFrame) {
                RebindDuplicatedOleObject(duplicatedOleFrame);
            }

            PowerPointShape? duplicate = CreateShapeFromElement(clone);
            if (duplicate == null) {
                throw new InvalidOperationException("Duplicated shape type is not supported.");
            }

            if (offsetX != OfficeLength.Zero || offsetY != OfficeLength.Zero) {
                duplicate.Left += offsetX;
                duplicate.Top += offsetY;
            }

            parent.InsertAfter(clone, shape.Element);
            InsertTrackedShape(index + 1, duplicate);
            return duplicate;
        }




        /// <summary>
        ///     Moves the shape one step forward in z-order.
        /// </summary>
        public void BringForward(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index >= ShapeList.Count - 1) {
                return;
            }

            PowerPointShape next = ShapeList[index + 1];
            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            MoveDrawingNode(parent, element, next.XmlElement.NextNode(), afterAdjacentMarkup: false);
            part.MarkEdited();

            ShapeList[index] = next;
            ShapeList[index + 1] = shape;
        }

        /// <summary>
        ///     Moves the shape one step backward in z-order.
        /// </summary>
        public void SendBackward(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index <= 0) {
                return;
            }

            PowerPointShape previous = ShapeList[index - 1];
            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            MoveDrawingNode(parent, element, previous.XmlElement, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList[index] = previous;
            ShapeList[index - 1] = shape;
        }

        /// <summary>
        ///     Moves the shape to the front (top) of the z-order.
        /// </summary>
        public void BringToFront(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index >= ShapeList.Count - 1) {
                return;
            }

            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            OfficeXmlNode extension = FindTerminalPresentationExtension(parent);
            MoveDrawingNode(parent, element, extension, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList.RemoveAt(index);
            ShapeList.Add(shape);
        }

        private static OfficeXmlNode FindTerminalPresentationExtension(OfficeXmlNode tree) =>
            FindTerminalExtension(tree, OfficeXmlNamespaces.PresentationML);

        internal static OfficeXmlNode FindTerminalExtension(OfficeXmlNode tree, int extensionNamespace) {
            OfficeXmlNode last = tree.LastChild;
            if (last.Is(extensionNamespace, "extLst")) return last;
            if (!last.Is(MarkupCompatibilityNamespace, "AlternateContent")) return OfficeXmlNode.None;

            // Keep a terminal wrapper in place if any compatibility view supplies the extension list.
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(last);
            while (pending.Count > 0) {
                foreach (OfficeXmlNode branch in pending.Pop().Children()) {
                    if (!branch.Is(MarkupCompatibilityNamespace, "Choice") &&
                        !branch.Is(MarkupCompatibilityNamespace, "Fallback")) continue;
                    if (branch.Child(extensionNamespace, "extLst").Exists) return last;
                    foreach (OfficeXmlNode nested in branch.Children(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                        pending.Push(nested);
                    }
                }
            }
            return OfficeXmlNode.None;
        }

        /// <summary>
        ///     Moves the shape to the back (bottom) of the z-order.
        /// </summary>
        public void SendToBack(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index <= 0) {
                return;
            }

            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);
            OfficeXmlNode insertBefore = ShapeList[0].XmlElement;

            MoveDrawingNode(parent, element, insertBefore, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList.RemoveAt(index);
            ShapeList.Insert(0, shape);
        }

        private static void MoveDrawingNode(OfficeXmlNode parent, OfficeXmlNode element, OfficeXmlNode reference, bool afterAdjacentMarkup) {
            if (element.Tree is { } tree) {
                tree.RemoveKeepingAdjacentMarkup(element.Node);
                int before = reference.IsNone ? OfficeXmlTree.NoNode : reference.Node;
                if (afterAdjacentMarkup) tree.InsertAfterAdjacentMarkup(parent.Node, element.Node, before);
                else tree.InsertBefore(parent.Node, element.Node, before);
            } else {
                element.Remove();
                parent.InsertBefore(element, reference);
            }
        }

        private static OfficeXmlNode RequireShapeParent(OfficeXmlNode element) {
            OfficeXmlNode parent = element.Parent;
            return parent.Exists ? parent : throw new InvalidOperationException("Shape is not attached to a slide.");
        }

        private int EnsureShapeOnSlide(PowerPointShape shape) {
            int index = ShapeList.IndexOf(shape);
            if (index < 0) {
                throw new ArgumentException("Shape does not belong to this slide.", nameof(shape));
            }

            return index;
        }

        private string GetDuplicateBaseName(PowerPointShape shape) {
            switch (shape) {
                case PowerPointAutoShape auto when auto.ShapeType != null:
                    return auto.ShapeType.Value.ToString();
                case PowerPointTextBox textBox when textBox.PlaceholderType == PowerPointPlaceholderType.Title:
                    return "Title";
                case PowerPointTextBox:
                    return "TextBox";
                case PowerPointImage:
                    return "Picture";
                case PowerPointTable:
                    return "Table";
                case PowerPointChart:
                    return "Chart";
                default:
                    return shape.Name ?? "Shape";
            }
        }

        private void UpdateNonVisualDrawingProperties(OpenXmlElement element, string baseName) {
            ApplyUniqueNonVisualDrawingProperties(element, baseName);

            if (element is GroupShape groupShape) {
                foreach (OpenXmlElement child in groupShape.ChildElements) {
                    UpdateDescendantNonVisualDrawingProperties(child);
                }
            }
        }

        private void UpdateDescendantNonVisualDrawingProperties(OpenXmlElement element) {
            string baseName = GetElementBaseName(element);
            ApplyUniqueNonVisualDrawingProperties(element, baseName);

            if (element is GroupShape groupShape) {
                foreach (OpenXmlElement child in groupShape.ChildElements) {
                    UpdateDescendantNonVisualDrawingProperties(child);
                }
            }
        }

        private void ApplyUniqueNonVisualDrawingProperties(OpenXmlElement element, string baseName) {
            string resolvedBaseName = string.IsNullOrWhiteSpace(baseName) ? "Shape" : baseName;
            string name = GenerateUniqueName(resolvedBaseName);
            uint id = AllocateShapeId();

            switch (element) {
                case Shape s: {
                    NonVisualShapeProperties nonVisual = s.NonVisualShapeProperties ??=
                        new NonVisualShapeProperties(
                            new NonVisualDrawingProperties(),
                            new NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                            new ApplicationNonVisualDrawingProperties());
                    NonVisualDrawingProperties drawing = nonVisual.NonVisualDrawingProperties ??=
                        new NonVisualDrawingProperties();
                    drawing.Id = id;
                    drawing.Name = name;
                    break;
                }
                case ConnectionShape c: {
                    NonVisualConnectionShapeProperties nonVisual = c.NonVisualConnectionShapeProperties ??=
                        new NonVisualConnectionShapeProperties(
                            new NonVisualDrawingProperties(),
                            new NonVisualConnectorShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties());
                    NonVisualDrawingProperties drawing = nonVisual.NonVisualDrawingProperties ??=
                        new NonVisualDrawingProperties();
                    drawing.Id = id;
                    drawing.Name = name;
                    break;
                }
                case Picture p: {
                    NonVisualPictureProperties nonVisual = p.NonVisualPictureProperties ??=
                        new NonVisualPictureProperties(
                            new NonVisualDrawingProperties(),
                            new NonVisualPictureDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties());
                    NonVisualDrawingProperties drawing = nonVisual.NonVisualDrawingProperties ??=
                        new NonVisualDrawingProperties();
                    drawing.Id = id;
                    drawing.Name = name;
                    break;
                }
                case GraphicFrame g: {
                    NonVisualGraphicFrameProperties nonVisual = g.NonVisualGraphicFrameProperties ??=
                        new NonVisualGraphicFrameProperties(
                            new NonVisualDrawingProperties(),
                            new NonVisualGraphicFrameDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties());
                    NonVisualDrawingProperties drawing = nonVisual.NonVisualDrawingProperties ??=
                        new NonVisualDrawingProperties();
                    drawing.Id = id;
                    drawing.Name = name;
                    break;
                }
                case GroupShape g: {
                    NonVisualGroupShapeProperties nonVisual = g.NonVisualGroupShapeProperties ??=
                        new NonVisualGroupShapeProperties(
                            new NonVisualDrawingProperties(),
                            new NonVisualGroupShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties());
                    NonVisualDrawingProperties drawing = nonVisual.NonVisualDrawingProperties ??=
                        new NonVisualDrawingProperties();
                    drawing.Id = id;
                    drawing.Name = name;
                    break;
                }
            }
        }

        private static string GetElementBaseName(OpenXmlElement element) {
            return element switch {
                Shape s => s.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Shape",
                ConnectionShape c => c.NonVisualConnectionShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Connector",
                Picture p => p.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Picture",
                GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<A.Table>() != null =>
                    g.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Table",
                GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<C.ChartReference>() != null =>
                    g.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Chart",
                GraphicFrame g => g.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value ?? "GraphicFrame",
                GroupShape g => g.NonVisualGroupShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Group",
                _ => "Shape"
            };
        }

        private PowerPointShape? CreateShapeFromElement(OpenXmlElement element) {
            return CreateShapeFromElement(element, SlidePart);
        }

        private PowerPointShape? WrapSdkSlideShape(OfficeXmlNode element, PowerPointPartRef owner) =>
            WrapPartShape(element, owner)?.AttachTo(this, owner.Current.SdkPart as OpenXmlPartContainer);

        internal static PowerPointShape? WrapPartShape(OfficeXmlNode element, PowerPointPartRef owner) {
            if (element.Tree != null) return PowerPointMasterSurface.CreatePackageShape(owner, element);
            return element.SdkElement is OpenXmlElement sdk && owner.Current.SdkPart is OpenXmlPartContainer part
                ? CreateShapeFromElement(sdk, part)
                : null;
        }

        internal static PowerPointShape? CreateShapeFromElement(OpenXmlElement element, OpenXmlPartContainer ownerPart) {
            switch (element) {
                case Shape s:
                    return s.TextBody != null ? new PowerPointTextBox(s, ownerPart) : new PowerPointAutoShape(s, ownerPart);
                case ConnectionShape c:
                    return new PowerPointConnectionShape(c, ownerPart);
                case Picture p:
                    if (ownerPart is SlidePart slidePart) {
                        return PowerPointMedia.TryGetMediaKind(p, out PowerPointMediaKind kind)
                            ? new PowerPointMedia(p, slidePart, kind)
                            : new PowerPointImage(p, slidePart);
                    }
                    return new PowerPointImage(p, ownerPart);
                case GroupShape g:
                    return new PowerPointGroupShape(g, ownerPart);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<A.Table>() != null:
                    return new PowerPointTable(g, ownerPart);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<C.ChartReference>() != null:
                    return new PowerPointChart(g, ownerPart);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<Dgm.RelationshipIds>() != null && ownerPart is SlidePart smartArtSlidePart:
                    return new PowerPointSmartArt(g, smartArtSlidePart);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<OleObject>() != null
                                         && ownerPart is SlidePart oleSlidePart:
                    return new PowerPointOleObject(g, oleSlidePart);
                default:
                    return null;
            }
        }

        private void RebindDuplicatedChart(GraphicFrame frame) {
            C.ChartReference? chartReference = frame.Graphic?.GraphicData?.GetFirstChild<C.ChartReference>();
            string originalRelationshipId = chartReference?.Id?.Value
                ?? throw new InvalidOperationException("Chart reference not found for duplicated shape.");
            ChartPart sourceChartPart = (ChartPart)SlidePart.GetPartById(originalRelationshipId);
            chartReference!.Id = CloneChartPart(sourceChartPart);
        }

        private void RebindDuplicatedOleObject(GraphicFrame frame) {
            OleObject ole = frame.Graphic?.GraphicData?
                .GetFirstChild<OleObject>()
                ?? throw new InvalidOperationException(
                    "OLE object definition not found for duplicated shape.");
            string sourceRelationshipId = ole.Id?.Value
                ?? throw new InvalidOperationException(
                    "OLE object relationship not found for duplicated shape.");
            EmbeddedObjectPart sourcePart = SlidePart.GetPartById(
                sourceRelationshipId) as EmbeddedObjectPart
                ?? throw new InvalidOperationException(
                    "The OLE relationship does not target an embedded-object part.");
            EmbeddedObjectPart targetPart = SlidePart
                .AddEmbeddedObjectPart(sourcePart.ContentType);
            CopyPartData(sourcePart, targetPart);
            ole.Id = SlidePart.GetIdOfPart(targetPart);
            uint frameId = frame.NonVisualGraphicFrameProperties?
                .NonVisualDrawingProperties?.Id?.Value
                ?? throw new InvalidOperationException(
                    "The duplicated OLE frame has no shape identifier.");
            ole.ShapeId = "_x0000_s" + frameId;
            Picture? preview = ole.GetFirstChild<Picture>();
            if (preview != null) {
                UpdateDescendantNonVisualDrawingProperties(preview);
            }
        }

        private string CloneChartPart(ChartPart sourceChartPart) {
            string relationshipId = GetNextRelationshipId(SlidePart);
            ChartPart targetChartPart = (ChartPart)AddNewPartWithContentType(SlidePart, sourceChartPart, relationshipId);
            try {
                C.ChartSpace? sourceChartSpace = sourceChartPart.ChartSpace;
                if (sourceChartSpace != null) {
                    targetChartPart.ChartSpace = (C.ChartSpace)sourceChartSpace.CloneNode(true);
                    targetChartPart.ChartSpace.Save();
                } else {
                    CopyPartData(sourceChartPart, targetChartPart);
                }
                CloneReferenceRelationships(sourceChartPart, targetChartPart);

                foreach (IdPartPair childPair in sourceChartPart.Parts) {
                    ClonePartRecursive(childPair.OpenXmlPart, targetChartPart, childPair.RelationshipId);
                }

                return relationshipId;
            } catch {
                try {
                    SlidePart.DeletePart(targetChartPart);
                } catch {
                    // Preserve the original clone failure when best-effort cleanup fails.
                }
                throw;
            }
        }

        private static void ClonePartRecursive(OpenXmlPart sourcePart, OpenXmlPartContainer targetContainer, string relationshipId) {
            ClonePartRecursive(sourcePart, targetContainer, relationshipId,
                new HashSet<OpenXmlPart>(), 0);
        }

        private static void ClonePartRecursive(
            OpenXmlPart sourcePart,
            OpenXmlPartContainer targetContainer,
            string relationshipId,
            HashSet<OpenXmlPart> activeParts,
            int depth) {
            if (depth >= MaxPartCloneDepth) {
                throw new InvalidDataException(
                    $"PowerPoint part relationships exceed the supported clone depth of {MaxPartCloneDepth}.");
            }
            if (!activeParts.Add(sourcePart)) {
                throw new InvalidDataException(
                    "PowerPoint part relationships contain a cycle and cannot be cloned safely.");
            }

            OpenXmlPart? clonedPart = null;
            try {
                clonedPart = sourcePart is ExtendedPart extendedPart
                    ? targetContainer.AddExtendedPart(extendedPart.RelationshipType, extendedPart.ContentType, relationshipId)
                    : AddNewPartWithContentType(targetContainer, sourcePart, relationshipId);

                CopyPartData(sourcePart, clonedPart);
                CloneReferenceRelationships(sourcePart, clonedPart);

                foreach (IdPartPair childPair in sourcePart.Parts) {
                    ClonePartRecursive(childPair.OpenXmlPart, clonedPart,
                        childPair.RelationshipId, activeParts, depth + 1);
                }
            } catch {
                if (clonedPart != null) {
                    try {
                        targetContainer.DeletePart(clonedPart);
                    } catch {
                        // Preserve the original clone failure; CloneChartPart
                        // removes the top-level chart relationship as well.
                    }
                }
                throw;
            } finally {
                activeParts.Remove(sourcePart);
            }
        }

        private static OpenXmlPart AddNewPartWithContentType(OpenXmlPartContainer container, OpenXmlPart sourcePart, string relationshipId) {
            return PowerPointPartFactory.AddNewPartLike(container, sourcePart, relationshipId);
        }

        private static void CopyPartData(OpenXmlPart sourcePart, OpenXmlPart targetPart) {
            using Stream sourceStream = sourcePart.GetStream(FileMode.Open, FileAccess.Read);
            using Stream targetStream = targetPart.GetStream(FileMode.Create, FileAccess.Write);
            sourceStream.CopyTo(targetStream);
        }

        private static void CloneReferenceRelationships(OpenXmlPartContainer source, OpenXmlPartContainer target) {
            foreach (ExternalRelationship rel in source.ExternalRelationships) {
                target.AddExternalRelationship(rel.RelationshipType, rel.Uri, rel.Id);
            }

            foreach (HyperlinkRelationship rel in source.HyperlinkRelationships) {
                target.AddHyperlinkRelationship(rel.Uri, rel.IsExternal, rel.Id);
            }
        }

        private static string GetNextRelationshipId(OpenXmlPartContainer container) {
            HashSet<string> existingRelationships = new(
                container.Parts.Select(part => part.RelationshipId)
                    .Concat(container.DataPartReferenceRelationships.Select(rel => rel.Id))
                    .Concat(container.ExternalRelationships.Select(rel => rel.Id))
                    .Concat(container.HyperlinkRelationships.Select(rel => rel.Id))
                    .Where(id => !string.IsNullOrEmpty(id)),
                StringComparer.Ordinal);

            int nextId = 1;
            string relationshipId;
            do {
                relationshipId = "rId" + nextId;
                nextId++;
            } while (!existingRelationships.Add(relationshipId));

            return relationshipId;
        }
    }
}
