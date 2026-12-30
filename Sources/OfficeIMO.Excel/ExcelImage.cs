using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents a worksheet image anchored in the drawing layer.
    /// </summary>
    public sealed partial class ExcelImage : ExcelDrawingObject {
        private readonly ExcelDrawingHandle _drawingHandle;
        internal override ExcelDrawingHandle DrawingHandle => _drawingHandle;
        /// <summary>The image's <c>xdr:pic</c> in the worksheet drawing.</summary>
        private OfficeXmlNode PictureNode => _drawingHandle.Element;
        /// <summary>The anchor (one-cell, two-cell or absolute) that holds the picture.</summary>
        private OfficeXmlNode AnchorNode => ExcelDrawingAnchorGeometry.FindAnchor(PictureNode);
        /// <summary>The worksheet drawing part that holds the picture.</summary>
        private ExcelPartRef DrawingsPartRef => _drawingHandle.Part;
        private readonly ExcelDocument _document;

        internal ExcelImage(OfficeXmlNode picture, OfficeXmlNode anchor, ExcelPartRef drawingsPart, ExcelSheet sheet) {
            if (anchor.IsNone) throw new ArgumentNullException(nameof(anchor));
            _drawingHandle = new ExcelDrawingHandle(picture, drawingsPart, sheet);
            _document = sheet.Document;
        }

        /// <summary>
        /// Gets or sets the image drawing name.
        /// </summary>
        public override string Name {
            get => DrawingProperties.Attribute("name") ?? string.Empty;
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (properties.Exists) {
                    properties.SetAttribute("name", value ?? string.Empty);
                    Save();
                }
            }
        }

        /// <summary>
        /// Gets or sets the accessible title of the image (the drawing's <c>title</c>), shown by screen readers with <see cref="AltText"/>.
        /// </summary>
        public string AltTextTitle {
            get => DrawingProperties.Attribute("title") ?? string.Empty;
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (properties.Exists) {
                    properties.SetAttribute("title", value ?? string.Empty);
                    Save();
                }
            }
        }

        /// <summary>
        /// Gets or sets DrawingML picture transparency from 0 through 100 percent.
        /// Null removes the explicit alpha transform.
        /// </summary>
        public int? TransparencyPercent {
            get {
                int? amount = Blip.Child(A, "alphaModFix").Int32Attribute("amt");
                return amount.HasValue
                    ? (int)Math.Round((100000 - amount.Value) / 1000D)
                    : null;
            }
            set {
                if (value is < 0 or > 100) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Transparency must be between 0 and 100.");
                }
                OfficeXmlNode blip = Blip;
                if (blip.IsNone) return;
                OfficeXmlNode alpha = blip.Child(A, "alphaModFix");
                if (!value.HasValue) {
                    if (alpha.Exists) alpha.Remove();
                    Save();
                    return;
                }
                foreach (OfficeXmlNode transform in blip.Children().ToList()) {
                    if (transform.LocalName.StartsWith("alpha", StringComparison.Ordinal)) transform.Remove();
                }
                alpha = blip.New(A, "alphaModFix").Attr("amt", checked((int)Math.Round((100D - value.Value) * 1000D,
                    MidpointRounding.AwayFromZero)));
                OfficeXmlNode extensions = blip.Child(A, "extLst");
                if (extensions.Exists) blip.InsertBefore(alpha, extensions);
                else blip.Append(alpha);
                Save();
            }
        }

        /// <summary>
        /// Gets or sets the image alternative text (the drawing's <c>descr</c>). Setting it clears <see cref="Decorative"/>.
        /// </summary>
        public string AltText {
            get => DrawingProperties.Attribute("descr") ?? string.Empty;
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (properties.Exists) {
                    properties.SetAttribute("descr", value ?? string.Empty);
                    if (!string.IsNullOrEmpty(value)) ExcelDrawingAccessibility.ClearDecorative(properties);
                    Save();
                }
            }
        }

        /// <summary>
        /// Gets or sets whether Excel keeps the picture aspect ratio locked when the picture is resized.
        /// </summary>
        public bool LockAspectRatio {
            get => PictureDrawingProperties.Child(A, "picLocks").BooleanAttribute("noChangeAspect") ?? false;
            set => SetLockAspectRatio(value);
        }

        /// <summary>
        /// Gets the 1-based row index where the image is anchored, when available.
        /// </summary>
        public int RowIndex => ExcelDrawingAnchorGeometry.FromRow(AnchorNode) + 1;

        /// <summary>
        /// Gets the 1-based column index where the image is anchored, when available.
        /// </summary>
        public int ColumnIndex => ExcelDrawingAnchorGeometry.FromColumn(AnchorNode) + 1;

        /// <summary>
        /// Gets or sets the image width as a document length, before any rotation.
        /// </summary>
        public OfficeLength Width {
            get => OfficeLength.Emus(FrameSize.Width);
            set => SetSize(value, Height);
        }

        /// <summary>
        /// Gets or sets the image height as a document length, before any rotation.
        /// </summary>
        public OfficeLength Height {
            get => OfficeLength.Emus(FrameSize.Height);
            set => SetSize(Width, value);
        }

        /// <summary>
        /// Gets the image horizontal offset from the anchor cell origin as a document length.
        /// </summary>
        public OfficeLength OffsetX => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromColumnOffset(AnchorNode));

        /// <summary>
        /// Gets the image vertical offset from the anchor cell origin as a document length.
        /// </summary>
        public OfficeLength OffsetY => OfficeLength.Emus(ExcelDrawingAnchorGeometry.FromRowOffset(AnchorNode));

        /// <summary>
        /// Gets whether the image is positioned with a two-cell drawing anchor.
        /// </summary>
        public bool HasTwoCellAnchor => AnchorNode.Is(Xdr, "twoCellAnchor");

        /// <summary>
        /// Gets whether the image is positioned with an absolute drawing anchor.
        /// </summary>
        public bool HasAbsoluteAnchor => AnchorNode.Is(Xdr, "absoluteAnchor");

        /// <summary>The cells the picture covers. With <paramref name="hiddenCells"/> hidden rows and columns take no space.</summary>
        internal ExcelVisibleDrawingAnchor ReadCellAnchor(Utilities.ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden = false,
            Utilities.ExcelWorksheetGeometryIndex? cellSizes = null) =>
            ExcelVisibleDrawingAnchor.Read(AnchorNode, Transform, DrawingsPartRef,
                OutlineLength(horizontal: true, cellSizes), OutlineLength(horizontal: false, cellSizes), hiddenCells, defaultRowsHidden);

        /// <summary>The size of the picture before it is turned, over cells with the sizes of an output.</summary>
        internal (OfficeLength Width, OfficeLength Height) GetFrameSize(Utilities.ExcelWorksheetGeometryIndex? cellSizes) {
            (long width, long height) = ExcelDrawingAnchorGeometry.GetFrameSizeEmu(AnchorNode, Transform, DrawingsPartRef, cellSizes);
            return (OfficeLength.Emus(width), OfficeLength.Emus(height));
        }

        // The extent of the cell anchor, which surrounds the turned outline after a quarter turn.
        private OfficeLength OutlineLength(bool horizontal, Utilities.ExcelWorksheetGeometryIndex? cellSizes) =>
            horizontal != IsQuarterTurned ? GetFrameSize(cellSizes).Width : GetFrameSize(cellSizes).Height;

        /// <summary>Whether the picture has no place on the worksheet, so that outputs leave it out.</summary>
        internal bool HasBrokenAnchor => ExcelDrawingAnchorGeometry.IsBroken(AnchorNode, Transform, DrawingsPartRef);

        internal ExcelDrawingPlacement Placement => ExcelDrawingAnchorGeometry.GetPlacement(AnchorNode);

        /// <summary>
        /// Gets the 1-based ending row index for two-cell anchored images, when available.
        /// </summary>
        public int? ToRowIndex => ExcelDrawingAnchorGeometry.TryGetToRow(AnchorNode, out int row) ? row + 1 : null;

        /// <summary>
        /// Gets the 1-based ending column index for two-cell anchored images, when available.
        /// </summary>
        public int? ToColumnIndex => ExcelDrawingAnchorGeometry.TryGetToColumn(AnchorNode, out int column) ? column + 1 : null;

        /// <summary>
        /// Gets the horizontal offset from the two-cell ending marker column as a document length.
        /// </summary>
        public OfficeLength ToOffsetX => OfficeLength.Emus(ExcelDrawingAnchorGeometry.ToColumnOffset(AnchorNode));

        /// <summary>
        /// Gets the vertical offset from the two-cell ending marker row as a document length.
        /// </summary>
        public OfficeLength ToOffsetY => OfficeLength.Emus(ExcelDrawingAnchorGeometry.ToRowOffset(AnchorNode));

        /// <summary>
        /// Tries to read the image bounds when it is positioned by an absolute worksheet drawing anchor. The bounds
        /// describe the image before any rotation.
        /// </summary>
        public bool TryGetAbsoluteAnchorBounds(out OfficeLength x, out OfficeLength y, out OfficeLength width, out OfficeLength height)
            => ExcelDrawingAnchorGeometry.TryGetAbsoluteBounds(AnchorNode, Transform, DrawingsPartRef, out x, out y, out width, out height);

        /// <summary>
        /// Sets the ending marker for a two-cell anchored image using 1-based worksheet marker coordinates.
        /// </summary>
        /// <param name="toRow">1-based ending row marker.</param>
        /// <param name="toColumn">1-based ending column marker.</param>
        /// <param name="toOffsetX">Horizontal offset from the ending marker column.</param>
        /// <param name="toOffsetY">Vertical offset from the ending marker row.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelImage SetTwoCellEndingMarker(int toRow, int toColumn, OfficeLength toOffsetX = default, OfficeLength toOffsetY = default) {
            ArgumentOutOfRangeException.ThrowIfLessThan(toRow, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(toColumn, 1);
            if (toOffsetX.ToEmus() < 0) throw new ArgumentOutOfRangeException(nameof(toOffsetX));
            if (toOffsetY.ToEmus() < 0) throw new ArgumentOutOfRangeException(nameof(toOffsetY));
            return SetNativeTwoCellEndingMarker(toRow, toColumn, toOffsetX, toOffsetY);
        }

        /// <summary>Restores signed native marker offsets after an importing adapter has bounded its geometry.</summary>
        internal ExcelImage SetNativeTwoCellEndingMarker(int toRow, int toColumn, OfficeLength toOffsetX, OfficeLength toOffsetY) {
            RequireUngrouped(PictureNode, "resize");
            ExcelDrawingAnchorGeometry.SetTwoCellEndingMarker(AnchorNode, toRow, toColumn, toOffsetX, toOffsetY);
            Save();
            return this;
        }

        /// <summary>
        /// Gets or sets the source crop as edge fractions, where 0 keeps an edge and 1 removes the full dimension.
        /// <see cref="OfficeImageSourceCrop.None"/> removes the crop.
        /// </summary>
        public OfficeImageSourceCrop Crop {
            get {
                OfficeXmlNode rectangle = CropRectangle;
                return new OfficeImageSourceCrop(GetCropRatio(rectangle.Int32Attribute("l")), GetCropRatio(rectangle.Int32Attribute("t")),
                    GetCropRatio(rectangle.Int32Attribute("r")), GetCropRatio(rectangle.Int32Attribute("b")));
            }
            set => SetCropRatio(value.Left, value.Top, value.Right, value.Bottom);
        }

        /// <summary>
        /// Gets or sets clockwise image rotation in degrees. The image keeps its size and starting cell.
        /// </summary>
        public double Rotation {
            get => GetRotationDegrees(Transform.Int32Attribute("rot"));
            set => SetRotation(value);
        }

        /// <summary>
        /// Gets or sets whether the image is flipped horizontally.
        /// </summary>
        public bool HorizontalFlip {
            get => Transform.BooleanAttribute("flipH") ?? false;
            set => SetFlip(value, VerticalFlip);
        }

        /// <summary>
        /// Gets or sets whether the image is flipped vertically.
        /// </summary>
        public bool VerticalFlip {
            get => Transform.BooleanAttribute("flipV") ?? false;
            set => SetFlip(HorizontalFlip, value);
        }

        /// <summary>
        /// Gets this image anchor's zero-based order in the worksheet drawing layer.
        /// </summary>
        public int DrawingOrder => ExcelDrawingMarkup.AnchorOrder(DrawingsPartRef.Root, AnchorNode);

        /// <summary>
        /// Gets the image content type, such as image/png or image/jpeg. An SVG picture reports its SVG, not the PNG fallback.
        /// </summary>
        public string ContentType {
            get {
                ExcelPartRef imagePart = ImagePart;
                return imagePart.IsNone ? string.Empty : imagePart.ContentType;
            }
        }

        /// <summary>
        /// Returns a copy of the image bytes from the worksheet drawing relationship. An SVG picture returns its SVG.
        /// </summary>
        public byte[] ToBytes() {
            ExcelPartRef imagePart = ImagePart;
            if (imagePart.IsNone) {
                return Array.Empty<byte>();
            }

            return imagePart.ReadAllBytes();
        }

        /// <summary>
        /// Gets the size of the image payload in bytes, or 0 when the picture has no image part.
        /// </summary>
        public long Length {
            get {
                ExcelPartRef imagePart = ImagePart;
                if (imagePart.IsNone) return 0;
                using Stream stream = imagePart.OpenRead();
                if (stream.CanSeek) return stream.Length;
                long length = 0;
                var buffer = new byte[81920];
                int read;
                while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) length += read;
                return length;
            }
        }

        /// <summary>
        /// Opens a read-only stream over a copy of the image bytes. An SVG picture returns its SVG.
        /// </summary>
        public Stream OpenRead() => new MemoryStream(ToBytes(), writable: false);

        internal bool TryReadBytes(out byte[] bytes) =>
            TryReadBytes(ExcelImageExportOptions.DefaultMaxTotalSourceImageBytes, out bytes);

        internal bool TryReadBytes(long remainingAggregateBytes, out byte[] bytes) {
            ExcelPartRef imagePart = ImagePart;
            if (imagePart.IsNone) {
                bytes = Array.Empty<byte>();
                return false;
            }

            using Stream source = imagePart.OpenRead();
            return ExcelImageExportLimits.TryReadSourceImageBytes(source, remainingAggregateBytes, out bytes);
        }

        /// <summary>
        /// Sets image title and description metadata.
        /// </summary>
        internal ExcelImage SetAltText(string description, string? title = null) {
            OfficeXmlNode properties = DrawingProperties;
            if (properties.Exists) {
                properties.SetAttribute("descr", description ?? string.Empty);
                ExcelDrawingAccessibility.ClearDecorative(properties);
                if (title != null) {
                    properties.SetAttribute("title", title);
                }
                Save();
            }

            return this;
        }

        /// <summary>
        /// Gets or sets whether the image is decorative, so screen readers and accessibility checks skip it. Setting true clears
        /// <see cref="AltText"/> and <see cref="AltTextTitle"/> and sets the Office decorative flag.
        /// </summary>
        public bool Decorative {
            get => ExcelDrawingAccessibility.IsDecorative(DrawingProperties);
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (!properties.Exists) return;
                if (value) ExcelDrawingAccessibility.MarkDecorative(properties);
                else ExcelDrawingAccessibility.ClearDecorative(properties);
                Save();
            }
        }

        private void SetLockAspectRatio(bool locked) {
            OfficeXmlNode drawingProps = PictureDrawingProperties;
            if (drawingProps.IsNone) {
                return;
            }

            OfficeXmlNode locks = drawingProps.Child(A, "picLocks");
            if (locks.IsNone) {
                locks = drawingProps.Append(drawingProps.New(A, "picLocks"));
            }

            locks.SetBooleanAttribute("noChangeAspect", locked);
            Save();
        }

        /// <summary>
        /// Sets clockwise image rotation in degrees.
        /// </summary>
        /// <param name="degrees">Clockwise rotation in degrees. Fractional values are supported by DrawingML.</param>
        internal ExcelImage SetRotation(double degrees) {
            if (double.IsNaN(degrees) || double.IsInfinity(degrees)) {
                throw new ArgumentOutOfRangeException(nameof(degrees), "Rotation must be a finite number of degrees.");
            }

            OfficeXmlNode transform = EnsureTransform();
            if (transform.IsNone) return this;
            ExcelDrawingAnchorGeometry.SetRotation(AnchorNode, transform, DrawingsPartRef, ExcelDrawingAnchorGeometry.RotationUnits(degrees));
            Save();
            return this;
        }

        /// <summary>Gives an imported picture its rotation and the size of its anchor, which surrounds the turned picture.</summary>
        internal void SetImportedFrame(long anchorWidth, long anchorHeight, double degrees, (long X, long Y)? groupPlace = null) {
            OfficeXmlNode transform = EnsureTransform();
            if (transform.IsNone) return;
            if (degrees != 0D) transform.SetInt32Attribute("rot", ExcelDrawingAnchorGeometry.RotationUnits(degrees));
            var frame = ExcelDrawingAnchorGeometry.SwapForQuarterTurn((groupPlace?.X ?? 0L, groupPlace?.Y ?? 0L, anchorWidth, anchorHeight), transform);
            ExcelDrawingAnchorGeometry.SetFrame(transform, groupPlace == null ? 0L : frame.X, groupPlace == null ? 0L : frame.Y, frame.Width, frame.Height);
            Save();
        }

        /// <summary>
        /// Sets image crop ratios, where 0 means no crop and 1 means the full source dimension.
        /// </summary>
        internal ExcelImage SetCropRatio(double left, double top, double right, double bottom) {
            ValidateCropRatio(left, nameof(left));
            ValidateCropRatio(top, nameof(top));
            ValidateCropRatio(right, nameof(right));
            ValidateCropRatio(bottom, nameof(bottom));

            OfficeXmlNode blipFill = PictureNode.Child(Xdr, "blipFill");
            if (blipFill.IsNone) {
                return this;
            }

            if (left == 0D && top == 0D && right == 0D && bottom == 0D) {
                OfficeXmlNode existing = blipFill.Child(A, "srcRect");
                if (existing.Exists) existing.Remove();
                Save();
                return this;
            }

            OfficeXmlNode rectangle = blipFill.Child(A, "srcRect");
            if (rectangle.IsNone) {
                rectangle = blipFill.New(A, "srcRect");
                OfficeXmlNode blip = blipFill.Child(A, "blip");
                rectangle = blip.Exists ? blip.InsertAfterSelf(rectangle) : blipFill.InsertBefore(rectangle, blipFill.FirstChild);
            }

            rectangle.SetInt32Attribute("l", ToCropPercentage(left));
            rectangle.SetInt32Attribute("t", ToCropPercentage(top));
            rectangle.SetInt32Attribute("r", ToCropPercentage(right));
            rectangle.SetInt32Attribute("b", ToCropPercentage(bottom));
            Save();
            return this;
        }

        /// <summary>
        /// Sets image flip transforms.
        /// </summary>
        internal ExcelImage SetFlip(bool horizontal, bool vertical) {
            OfficeXmlNode transform = EnsureTransform();
            if (transform.IsNone) return this;
            ExcelDrawingAnchorGeometry.SetFlips(AnchorNode, transform, DrawingsPartRef, horizontal, vertical);
            Save();
            return this;
        }

        /// <summary>
        /// Sets the image size as a document length.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelImage SetSize(OfficeLength width, OfficeLength height) {
            if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));

            RequireUngrouped(PictureNode, "resize");
            ExcelDrawingAnchorGeometry.SetSize(AnchorNode, Transform, DrawingsPartRef, width, height);
            Save();
            return this;
        }

        /// <summary>
        /// Scales the image from its current size by the specified percentage.
        /// </summary>
        /// <param name="percent">Percentage of the current image size. For example, 20 means 20%.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelImage SetSizePercent(double percent) {
            if (double.IsNaN(percent) || double.IsInfinity(percent) || percent <= 0) {
                throw new ArgumentOutOfRangeException(nameof(percent), "Scale percentage must be a positive finite number.");
            }

            OfficeLength width = Width * (percent / 100D);
            OfficeLength height = Height * (percent / 100D);
            if (width <= OfficeLength.Zero) width = OfficeLength.Emus(1);
            if (height <= OfficeLength.Zero) height = OfficeLength.Emus(1);
            return SetSize(width, height);
        }

        /// <summary>
        /// Moves the image to a one-cell anchor position and optionally applies length offsets.
        /// </summary>
        /// <param name="row">1-based target row.</param>
        /// <param name="column">1-based target column.</param>
        /// <param name="offsetX">Horizontal offset from the cell edge, as a document length.</param>
        /// <param name="offsetY">Vertical offset from the cell edge, as a document length.</param>
        public ExcelImage MoveTo(int row, int column, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            RequireUngrouped(PictureNode, "move");
            ExcelDrawingAnchorGeometry.MoveTo(AnchorNode, Transform, DrawingsPartRef, row, column, offsetX, offsetY);
            Save();
            return this;
        }

        private OfficeXmlNode DrawingProperties
            => PictureNode.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPr");

        private OfficeXmlNode PictureDrawingProperties
            => PictureNode.Child(Xdr, "nvPicPr").Child(Xdr, "cNvPicPr");

        private OfficeXmlNode Blip
            => PictureNode.Child(Xdr, "blipFill").Child(A, "blip");

        private OfficeXmlNode CropRectangle
            => PictureNode.Child(Xdr, "blipFill").Child(A, "srcRect");

        private OfficeXmlNode Transform
            => PictureNode.Child(Xdr, "spPr").Child(A, "xfrm");

        private OfficeXmlNode EnsureTransform() {
            OfficeXmlNode shapeProperties = PictureNode.Child(Xdr, "spPr");
            if (shapeProperties.IsNone) {
                return default;
            }

            OfficeXmlNode transform = shapeProperties.Child(A, "xfrm");
            if (transform.IsNone) {
                transform = shapeProperties.New(A, "xfrm");
                transform.With(
                    transform.New(A, "off").Attr("x", 0L).Attr("y", 0L),
                    transform.New(A, "ext").Attr("cx", FrameSize.Width).Attr("cy", FrameSize.Height));
                transform = shapeProperties.InsertBefore(transform, shapeProperties.FirstChild);
            }

            return transform;
        }

        // A picture with an SVG extension is that SVG; its ordinary blip is only the raster fallback.
        private ExcelPartRef ImagePart {
            get {
                ExcelPartRef svg = ResolveImagePart(GetSvgRelationshipId());
                return svg.Exists ? svg : FallbackImagePart;
            }
        }

        private ExcelPartRef FallbackImagePart => ResolveImagePart(Blip.RelationshipAttribute("embed"));

        private string? GetSvgRelationshipId() {
            foreach (OfficeXmlNode vector in ExcelDrawingXml.Descendants(Blip, SvgUri, "svgBlip")) {
                string? id = vector.RelationshipAttribute("embed");
                if (!string.IsNullOrEmpty(id)) return id;
            }
            return null;
        }

        private const string SvgUri = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

        /// <summary>Returns the raster fallback of an SVG picture, for renderers that cannot draw its SVG.</summary>
        internal bool TryGetRasterFallback(out byte[] bytes, out string contentType, long? remainingBytes = null) {
            bytes = Array.Empty<byte>();
            contentType = string.Empty;
            if (GetSvgRelationshipId() == null) return false;
            ExcelPartRef fallback = FallbackImagePart;
            if (fallback.IsNone) return false;
            using Stream source = fallback.OpenRead();
            contentType = fallback.ContentType;
            return ExcelImageExportLimits.TryReadSourceImageBytes(source,
                remainingBytes ?? ExcelImageExportOptions.DefaultMaxTotalSourceImageBytes, out bytes);
        }

        private ExcelPartRef ResolveImagePart(string? relationshipId) {
            if (string.IsNullOrWhiteSpace(relationshipId)) {
                return default;
            }

            ExcelPartRef part = DrawingsPartRef.GetPartById(relationshipId);
            return part.Kind == ExcelPartKind.Image ? part : default;
        }

        private void Save() {
            DrawingsPartRef.SaveRoot();
            _document.MarkPackageDirty();
        }

        private static double GetCropRatio(int? percentage) {
            if (!percentage.HasValue || percentage.Value <= 0) {
                return 0D;
            }

            return Math.Min(0.999D, percentage.Value / 100000D);
        }

        private static void ValidateCropRatio(double ratio, string parameterName) {
            if (double.IsNaN(ratio) || double.IsInfinity(ratio) || ratio < 0D || ratio >= 1D) {
                throw new ArgumentOutOfRangeException(parameterName, "Crop ratios must be finite values greater than or equal to 0 and less than 1.");
            }
        }

        private static int ToCropPercentage(double ratio) => (int)Math.Round(ratio * 100000D);

        private static double GetRotationDegrees(int? angle) {
            if (!angle.HasValue || angle.Value == 0) {
                return 0D;
            }

            double degrees = angle.Value / 60000D;
            degrees %= 360D;
            if (degrees < 0D) {
                degrees += 360D;
            }

            return degrees;
        }

        private (long Width, long Height) FrameSize => ExcelDrawingAnchorGeometry.GetFrameSizeEmu(AnchorNode, Transform, DrawingsPartRef);

        /// <summary>Whether the cell anchor surrounds the image's turned outline, with width and height exchanged.</summary>
        internal bool IsQuarterTurned => ExcelDrawingAnchorGeometry.IsQuarterTurned(Transform);
    }
}
