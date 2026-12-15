using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Shared editing surface of a slide master and a slide layout. Shapes, placeholders and the background
    ///     placed here are inherited by every slide that uses the master or layout.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public abstract class PowerPointMasterSurface {
        private const int P = OfficeXmlNamespaces.PresentationML;
        private const int D = OfficeXmlNamespaces.DrawingML;
        private bool _removed;

        internal PowerPointMasterSurface(PowerPointDocument document, PowerPointPartRef part) {
            Document = document;
            _part = part;
        }

        private readonly PowerPointPartRef _part;

        internal PowerPointDocument Document { get; }

        /// <summary>The part's name, which identifies the master or layout.</summary>
        internal string PartName => _part.Name;

        /// <summary>The master's or layout's part as it is held now.</summary>
        internal PowerPointPartRef PartRef => _part;

        /// <summary>The part's root element (<c>p:sldMaster</c> or <c>p:sldLayout</c>).</summary>
        internal OfficeXmlNode Root => PartRef.Root;

        /// <summary>The root element for an edit: an empty part gets one first, as the model added it.</summary>
        internal OfficeXmlNode EditableRoot {
            get {
                OfficeXmlNode root = Root;
                if (root.Exists) return root;
                if (Document.EditablePackage is not { } package)
                    throw new InvalidOperationException("The presentation cannot be edited.");
                if (!package.TryGetBinaryLength(PartName, out long length) || length != 0)
                    throw new InvalidDataException("The slide master or layout has no root element.");
                string localName = this is PowerPointSlideLayout ? "sldLayout" : "sldMaster";
                OfficeXmlTree empty = OfficeXmlTree.Create(package.Namespaces, P, localName);
                byte[] markup = empty.WriteElement(empty.Root);
                package.ReplacePart(PartName, markup, markup.Length);
                MarkEdited();
                return Root;
            }
        }

        /// <summary>The children of the root element, in sequence order.</summary>
        private protected abstract OfficeXmlChildOrder RootOrder { get; }

        private void MarkEdited() => PartRef.MarkEdited();

        /// <summary>The common slide data, added with a shape tree when missing.</summary>
        internal OfficeXmlNode CommonSlideData {
            get {
                OfficeXmlNode root = EditableRoot;
                OfficeXmlNode data = root.Child(P, "cSld");
                if (!data.IsNone) return data;
                data = root.AddOrdered(P, "cSld", RootOrder);
                data.Append(data.CreateElement(P, "spTree"));
                MarkEdited();
                return data;
            }
        }

        /// <summary>Display name shown in PowerPoint's Slide Master view.</summary>
        public string Name {
            get {
                ThrowIfRemoved();
                return CommonSlideData.Attribute("name") ?? string.Empty;
            }
            set {
                ThrowIfRemoved();
                ArgumentNullException.ThrowIfNull(value);
                CommonSlideData.SetAttribute("name", value);
                MarkEdited();
            }
        }

        /// <summary>Shapes drawn on this master or layout, in drawing order.</summary>
        public IReadOnlyList<PowerPointShape> Shapes {
            get {
                ThrowIfRemoved();
                OfficeXmlNode tree = ShapeTree;
                var shapes = new List<PowerPointShape>();
                foreach (OfficeXmlNode element in tree.Children()) {
                    if (PowerPointSlide.WrapPartShape(element, _part) is { } shape) shapes.Add(shape);
                }
                return shapes;
            }
        }

        /// <summary>The wrapper for a shape element of this surface.</summary>
        internal PowerPointShape WrapShape(OfficeXmlNode element) =>
            PowerPointSlide.WrapPartShape(element, _part)
            ?? throw new InvalidOperationException("The added element is not a shape.");

        /// <summary>A text box wrapper for a placeholder shape, with or without a text body, of this surface.</summary>
        internal PowerPointTextBox WrapTextBox(OfficeXmlNode element) => new PowerPointTextBox(_part, element);

        /// <summary>Placeholders defined on this master or layout.</summary>
        public IReadOnlyList<PowerPointTextBox> Placeholders =>
            Shapes.OfType<PowerPointTextBox>().Where(shape => shape.IsPlaceholder).ToList();

        /// <summary>Returns the first placeholder of the given type and, optionally, index.</summary>
        public PowerPointTextBox? GetPlaceholder(PowerPointPlaceholderType placeholderType, uint? index = null) =>
            Placeholders.FirstOrDefault(shape => shape.PlaceholderType == placeholderType
                && (index == null || shape.PlaceholderIndex == index));

        /// <summary>
        ///     Adds a placeholder that slides using this layout (or master) inherit: position, size and text
        ///     formatting. Title placeholders have no index; other types get the next free index when none is given.
        ///     Slide number and date placeholders carry their native fields.
        /// </summary>
        public PowerPointTextBox AddPlaceholder(PowerPointPlaceholderType placeholderType, OfficeRect bounds,
            uint? index = null, string? name = null) {
            ThrowIfRemoved();
            if (GetPlaceholder(placeholderType, index) != null && (index != null || IsSingleton(placeholderType))) {
                throw new InvalidOperationException("A " + placeholderType + " placeholder"
                    + (index == null ? string.Empty : " with index " + index.Value) + " already exists on '" + Name + "'.");
            }

            string typeToken = placeholderType.ToOpenXmlToken();
            uint? resolvedIndex = IsTitle(placeholderType) ? null : index ?? NextPlaceholderIndex();
            OfficeXmlNode tree = ShapeTree;
            OfficeXmlNode shape = CreateShape(tree, name ?? UniqueName(placeholderType + " Placeholder"), out OfficeXmlNode application);
            shape.Child(P, "nvSpPr").Child(P, "cNvSpPr").Append(shape.CreateElement(D, "spLocks")).SetAttribute("noGrp", "1");
            OfficeXmlNode placeholder = application.Append(application.CreateElement(P, "ph"));
            placeholder.SetAttribute("type", typeToken);
            placeholder.SetUInt32Attribute("idx", resolvedIndex);
            OfficeXmlNode properties = shape.Append(shape.CreateElement(P, "spPr"));
            properties.Append(CreateTransform(properties, bounds.Left, bounds.Top, bounds.Width, bounds.Height));
            properties.Append(CreatePresetGeometry(properties, "rect"));
            OfficeXmlNode body = shape.Append(shape.CreateElement(P, "txBody"));
            body.Append(body.CreateElement(D, "bodyPr"));
            body.Append(body.CreateElement(D, "lstStyle"));
            body.Append(CreatePlaceholderParagraph(body, placeholderType));
            shape = tree.InsertBefore(shape, PowerPointSlide.FindTerminalExtension(tree, P));
            MarkEdited();
            return (PowerPointTextBox)WrapShape(shape);
        }

        /// <summary>Adds an auto shape, such as a band or rule, drawn behind slide content on every slide.</summary>
        public PowerPointAutoShape AddShape(OfficePresetShapeType shapeType, OfficeLength left, OfficeLength top,
            OfficeLength width, OfficeLength height, string? name = null) {
            ThrowIfRemoved();
            string preset = shapeType.ToOpenXmlToken();
            OfficeXmlNode tree = ShapeTree;
            OfficeXmlNode shape = CreateShape(tree, name ?? UniqueName(shapeType.ToString()), out _);
            OfficeXmlNode properties = shape.Append(shape.CreateElement(P, "spPr"));
            properties.Append(CreateTransform(properties, left, top, width, height));
            properties.Append(CreatePresetGeometry(properties, preset));
            shape = tree.InsertBefore(shape, PowerPointSlide.FindTerminalExtension(tree, P));
            MarkEdited();
            return (PowerPointAutoShape)WrapShape(shape);
        }

        /// <summary>Adds fixed text, such as a confidentiality notice, shown on every slide.</summary>
        public PowerPointTextBox AddTextBox(string text, OfficeLength left, OfficeLength top, OfficeLength width,
            OfficeLength height) {
            ThrowIfRemoved();
            ArgumentNullException.ThrowIfNull(text);
            OfficeXmlNode tree = ShapeTree;
            OfficeXmlNode shape = CreateShape(tree, UniqueName("TextBox"), out _);
            shape.Child(P, "nvSpPr").Child(P, "cNvSpPr").SetAttribute("txBox", "1");
            OfficeXmlNode properties = shape.Append(shape.CreateElement(P, "spPr"));
            properties.Append(CreateTransform(properties, left, top, width, height));
            properties.Append(CreatePresetGeometry(properties, "rect"));
            properties.Append(properties.CreateElement(D, "noFill"));
            OfficeXmlNode body = shape.Append(shape.CreateElement(P, "txBody"));
            body.Append(body.CreateElement(D, "bodyPr")).SetAttribute("wrap", "square");
            body.Append(body.CreateElement(D, "lstStyle"));
            OfficeXmlNode paragraph = body.Append(body.CreateElement(D, "p"));
            PowerPointTextContent.InsertInlineContent(paragraph, text, default, default);
            shape = tree.InsertBefore(shape, PowerPointSlide.FindTerminalExtension(tree, P));
            MarkEdited();
            return (PowerPointTextBox)WrapShape(shape);
        }

        /// <summary>Adds a picture from a file, such as a logo, shown on every slide that uses this surface.</summary>
        /// <param name="imagePath">Path to the image file; the format is detected from the file.</param>
        /// <param name="bounds">Box the picture fits into; it keeps its aspect ratio inside the box.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
#pragma warning disable RS0026 // Each overload takes a different image input.
        public PowerPointImage AddImage(string imagePath, OfficeRect bounds, PowerPointImageOptions? options = null) {
            ArgumentNullException.ThrowIfNull(imagePath);
            if (!File.Exists(imagePath)) throw new FileNotFoundException("Image file not found.", imagePath);
            using FileStream stream = new(imagePath, FileMode.Open, FileAccess.Read);
            return PowerPointImageInput.Apply(AddImageCore(stream, PowerPointImageFormatExtensions.FromImagePath(imagePath), bounds), options);
        }

        /// <summary>Adds a picture from a stream, shown on every slide that uses this surface.</summary>
        /// <param name="image">Stream containing the image; the format is detected from the content.</param>
        /// <param name="bounds">Box the picture fits into; it keeps its aspect ratio inside the box.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
        public PowerPointImage AddImage(Stream image, OfficeRect bounds, PowerPointImageOptions? options = null) =>
            AddImage(PowerPointImageInput.ReadAll(image, nameof(image)), bounds, options);

        /// <summary>Adds a picture from image bytes, shown on every slide that uses this surface.</summary>
        /// <param name="image">The image bytes; the format is detected from the content.</param>
        /// <param name="bounds">Box the picture fits into; it keeps its aspect ratio inside the box.</param>
        /// <param name="options">Alternative text, decorative flag and link.</param>
        public PowerPointImage AddImage(byte[] image, OfficeRect bounds, PowerPointImageOptions? options = null) {
            OfficeImageFormat format = PowerPointImageInput.Detect(image, nameof(image));
            using var stream = new MemoryStream(image, writable: false);
            return PowerPointImageInput.Apply(AddImageCore(stream, format, bounds), options);
        }
#pragma warning restore RS0026

        private PowerPointImage AddImageCore(Stream image, OfficeImageFormat imageType, OfficeRect bounds) {
            ThrowIfRemoved();
            OfficeLength left = bounds.Left, top = bounds.Top, width = bounds.Width, height = bounds.Height;
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width.ToEmus(), nameof(bounds));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height.ToEmus(), nameof(bounds));
            string relationshipId = EmbedImage(image, imageType, out int pixelWidth, out int pixelHeight);
            OfficeXmlNode tree = ShapeTree;
            OfficeXmlNode picture = tree.CreateElement(P, "pic");
            OfficeXmlNode nonVisual = picture.Append(picture.CreateElement(P, "nvPicPr"));
            AppendDrawingProperties(nonVisual, NextShapeId(), UniqueName("Picture"));
            nonVisual.Append(nonVisual.CreateElement(P, "cNvPicPr")).Append(nonVisual.CreateElement(D, "picLocks")).SetAttribute("noChangeAspect", "1");
            nonVisual.Append(nonVisual.CreateElement(P, "nvPr"));
            OfficeXmlNode fill = picture.Append(picture.CreateElement(P, "blipFill"));
            fill.Append(fill.CreateElement(D, "blip")).SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            fill.Append(fill.CreateElement(D, "stretch")).Append(fill.CreateElement(D, "fillRect"));
            OfficeXmlNode properties = picture.Append(picture.CreateElement(P, "spPr"));
            properties.Append(CreateTransform(properties, left, top, width, height));
            properties.Append(CreatePresetGeometry(properties, "rect"));
            picture = tree.InsertBefore(picture, PowerPointSlide.FindTerminalExtension(tree, P));
            MarkEdited();
            var result = (PowerPointImage)WrapShape(picture);
            if (pixelWidth > 0 && pixelHeight > 0) result.ContainInFrame(pixelWidth, pixelHeight);
            else result.ContainInFrame();
            return result;
        }

        /// <summary>
        ///     Gets or sets a solid background. Setting <see langword="null" /> removes the local background, so a
        ///     layout falls back to its master's background.
        /// </summary>
        public OfficeColor? BackgroundColor {
            get {
                ThrowIfRemoved();
                return PowerPointDrawingColor.Read(CommonSlideData.Child(P, "bg").Child(P, "bgPr").Child(D, "solidFill"));
            }
            set {
                ThrowIfRemoved();
                if (value == null) {
                    ClearBackground();
                    return;
                }

                OfficeTheme? theme = PowerPointDrawingColor.NeedsTheme(value) ? PowerPointDrawingColor.ThemeFor(PartRef, null) : null;
                OfficeXmlNode data = CommonSlideData;
                SetBackgroundFill(PowerPointDrawingColor.CreateFill(data, value.Value, theme), null);
            }
        }

        /// <summary>Sets a stretched background picture.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundImage(string imagePath) {
            ArgumentNullException.ThrowIfNull(imagePath);
            if (!File.Exists(imagePath)) throw new FileNotFoundException("Image file not found.", imagePath);
            using FileStream stream = new(imagePath, FileMode.Open, FileAccess.Read);
            SetBackgroundImageFromStream(stream, PowerPointImageFormatExtensions.FromImagePath(imagePath));
        }

        /// <summary>Sets a stretched background picture from a stream. The format is detected from the content.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundImage(Stream image) {
            byte[] bytes = PowerPointImageInput.ReadAll(image, nameof(image));
            using var stream = new MemoryStream(bytes, writable: false);
            SetBackgroundImageFromStream(stream, PowerPointImageInput.Detect(bytes, nameof(image)));
        }

        private void SetBackgroundImageFromStream(Stream image, OfficeImageFormat imageType) {
            ThrowIfRemoved();
            string relationshipId = EmbedImage(image, imageType, out _, out _);
            OfficeXmlNode data = CommonSlideData;
            OfficeXmlNode fill = data.CreateElement(D, "blipFill");
            fill.Append(fill.CreateElement(D, "blip")).SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            fill.Append(fill.CreateElement(D, "stretch")).Append(fill.CreateElement(D, "fillRect"));
            SetBackgroundFill(fill, relationshipId);
        }

        /// <summary>Removes the local background so the inherited one shows.</summary>
        public void ClearBackground() {
            ThrowIfRemoved();
            OfficeXmlNode data = CommonSlideData;
            string? imageRelationship = BackgroundImageRelationship(data);
            data.RemoveChildren(P, "bg");
            MarkEdited();
            DeleteImageIfUnused(imageRelationship);
        }

        /// <summary>The shape tree, with the group properties PowerPoint requires added when missing.</summary>
        internal OfficeXmlNode ShapeTree {
            get {
                OfficeXmlNode data = CommonSlideData;
                OfficeXmlNode tree = data.Child(P, "spTree");
                if (tree.IsNone) {
                    tree = data.AddOrdered(P, "spTree", PCommonSlideDataView.Order);
                    MarkEdited();
                }
                if (tree.Child(P, "nvGrpSpPr").IsNone) {
                    OfficeXmlNode group = tree.CreateElement(P, "nvGrpSpPr");
                    AppendDrawingProperties(group, 1U, string.Empty);
                    group.Append(group.CreateElement(P, "cNvGrpSpPr"));
                    group.Append(group.CreateElement(P, "nvPr"));
                    tree.InsertBefore(group, tree.FirstChild);
                    MarkEdited();
                }

                if (tree.Child(P, "grpSpPr").IsNone) {
                    OfficeXmlNode properties = tree.CreateElement(P, "grpSpPr");
                    OfficeXmlNode transform = properties.Append(properties.CreateElement(D, "xfrm"));
                    foreach ((string point, string first, string second) in new[] { ("off", "x", "y"), ("ext", "cx", "cy"), ("chOff", "x", "y"), ("chExt", "cx", "cy") }) {
                        OfficeXmlNode added = transform.Append(transform.CreateElement(D, point));
                        added.SetAttribute(first, "0");
                        added.SetAttribute(second, "0");
                    }
                    tree.Child(P, "nvGrpSpPr").InsertAfterSelf(properties);
                    MarkEdited();
                }

                return tree;
            }
        }

        internal void MarkRemoved() => _removed = true;

        internal void ThrowIfRemoved() {
            if (_removed) throw new InvalidOperationException("This slide master or layout has been removed from the presentation.");
        }

        private static string? BackgroundImageRelationship(OfficeXmlNode data) =>
            data.Child(P, "bg").Child(P, "bgPr").Child(D, "blipFill").Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");

        // Replaces the background with one fill and an empty effect list.
        private void SetBackgroundFill(OfficeXmlNode fill, string? newImage) {
            OfficeXmlNode data = CommonSlideData;
            string? previousImage = BackgroundImageRelationship(data);
            data.RemoveChildren(P, "bg");
            OfficeXmlNode background = data.CreateElement(P, "bg");
            OfficeXmlNode properties = background.Append(background.CreateElement(P, "bgPr"));
            properties.Append(fill);
            properties.Append(properties.CreateElement(D, "effectLst"));
            data.InsertOrdered(background, PCommonSlideDataView.Order);
            MarkEdited();
            if (newImage == null || newImage != previousImage) DeleteImageIfUnused(previousImage);
        }

        // Embeds the image in the part and returns its relationship id, with the pixel size read from it when it can be.
        private string EmbedImage(Stream image, OfficeImageFormat imageType, out int pixelWidth, out int pixelHeight) {
            ArgumentNullException.ThrowIfNull(image);
            if (!image.CanRead) throw new ArgumentException("Image stream must be readable.", nameof(image));
            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(image, imageType);
            Stream source = normalized ?? image;
            OfficeImageFormat format = normalized != null ? OfficeImageFormat.Png : imageType;
            if (source.CanSeek) source.Position = 0;
            using var buffer = new MemoryStream();
            source.CopyTo(buffer);
            byte[] data = buffer.ToArray();
            if (!PowerPointImageSize.TryRead(data, out pixelWidth, out pixelHeight)) pixelWidth = pixelHeight = 0;
            PowerPointPartRef part = PartRef;
            if (Document.TryAddPackageImagePart(part.Name, data, PowerPointImageContentTypes.For(format),
                    PowerPointImageContentTypes.GetExtension(format), out string relationshipId, out _, out _)) {
                return relationshipId;
            }
            throw new InvalidOperationException("The owning part is not attached to an editable presentation.");
        }

        private void DeleteImageIfUnused(string? relationshipId) {
            if (string.IsNullOrEmpty(relationshipId)) return;
            PartRef.RemoveRelationshipIfUnused(relationshipId!, default);
        }

        // A new p:sp with its non-visual properties (id, name, drawing properties, application properties); the
        // application properties come back to receive a placeholder.
        private OfficeXmlNode CreateShape(OfficeXmlNode context, string name, out OfficeXmlNode application) {
            OfficeXmlNode shape = context.CreateElement(P, "sp");
            OfficeXmlNode nonVisual = shape.Append(shape.CreateElement(P, "nvSpPr"));
            AppendDrawingProperties(nonVisual, NextShapeId(), name);
            nonVisual.Append(nonVisual.CreateElement(P, "cNvSpPr"));
            application = nonVisual.Append(nonVisual.CreateElement(P, "nvPr"));
            return shape;
        }

        private static void AppendDrawingProperties(OfficeXmlNode parent, uint id, string name) {
            OfficeXmlNode drawing = parent.Append(parent.CreateElement(P, "cNvPr"));
            drawing.SetUInt32Attribute("id", id);
            drawing.SetAttribute("name", name);
        }

        private uint NextShapeId() {
            uint max = 1U;
            bool any = false;
            foreach (OfficeXmlNode drawing in ShapeTree.ContentDescendants(P, "cNvPr")) {
                uint id = drawing.UInt32Attribute("id") ?? 0U;
                max = any ? Math.Max(max, id) : id;
                any = true;
            }
            return (any ? max : 1U) + 1U;
        }

        private string UniqueName(string baseName) {
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode drawing in ShapeTree.ContentDescendants(P, "cNvPr")) names.Add(drawing.Attribute("name") ?? string.Empty);
            int index = 1;
            string name;
            do {
                name = baseName + " " + index++;
            } while (names.Contains(name));
            return name;
        }

        private uint NextPlaceholderIndex() {
            uint max = 0U;
            foreach (OfficeXmlNode placeholder in ShapeTree.ContentDescendants(P, "ph")) max = Math.Max(max, placeholder.UInt32Attribute("idx") ?? 0U);
            return max + 1U;
        }

        private static bool IsTitle(PowerPointPlaceholderType type) =>
            type is PowerPointPlaceholderType.Title or PowerPointPlaceholderType.CenteredTitle;

        private static bool IsSingleton(PowerPointPlaceholderType type) =>
            IsTitle(type) || type is PowerPointPlaceholderType.SubTitle or PowerPointPlaceholderType.Footer
                or PowerPointPlaceholderType.SlideNumber or PowerPointPlaceholderType.DateAndTime;

        private static OfficeXmlNode CreatePlaceholderParagraph(OfficeXmlNode context, PowerPointPlaceholderType type) {
            string? fieldType = type switch {
                PowerPointPlaceholderType.SlideNumber => "slidenum",
                PowerPointPlaceholderType.DateAndTime => "datetime1",
                _ => null
            };
            OfficeXmlNode paragraph = context.CreateElement(D, "p");
            if (fieldType != null) {
                OfficeXmlNode field = paragraph.Append(paragraph.CreateElement(D, "fld"));
                field.SetAttribute("id", "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
                field.SetAttribute("type", fieldType);
                field.Append(field.CreateElement(D, "rPr")).SetAttribute("lang", "en-US");
                field.Append(field.CreateElement(D, "t")).SetInnerText(fieldType == "slidenum" ? "‹#›" : string.Empty);
            }
            paragraph.Append(paragraph.CreateElement(D, "endParaRPr")).SetAttribute("lang", "en-US");
            return paragraph;
        }

        private static OfficeXmlNode CreateTransform(OfficeXmlNode context, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height) {
            OfficeXmlNode transform = context.CreateElement(D, "xfrm");
            OfficeXmlNode offset = transform.Append(transform.CreateElement(D, "off"));
            offset.SetInt64Attribute("x", left.ToEmus());
            offset.SetInt64Attribute("y", top.ToEmus());
            OfficeXmlNode extents = transform.Append(transform.CreateElement(D, "ext"));
            extents.SetInt64Attribute("cx", width.ToEmus());
            extents.SetInt64Attribute("cy", height.ToEmus());
            return transform;
        }

        private static OfficeXmlNode CreatePresetGeometry(OfficeXmlNode context, string preset) {
            OfficeXmlNode geometry = context.CreateElement(D, "prstGeom");
            geometry.SetAttribute("prst", preset);
            geometry.Append(geometry.CreateElement(D, "avLst"));
            return geometry;
        }
    }
}
