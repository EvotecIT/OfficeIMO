using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>What a shape or table cell is filled with.</summary>
    public enum PowerPointFillKind {
        /// <summary>No fill: the shape or cell is transparent.</summary>
        None,
        /// <summary>One colour.</summary>
        Solid,
        /// <summary>A gradient between two or more colours.</summary>
        Gradient,
        /// <summary>A picture, stretched or tiled.</summary>
        Picture,
        /// <summary>A two-colour pattern.</summary>
        Pattern,
        /// <summary>The fill of the group the shape belongs to.</summary>
        Group,
        /// <summary>
        /// A local fill this model can't describe, such as a pattern in a transformed theme colour. Assigning it back
        /// to the same shape or cell keeps it as it was.
        /// </summary>
        Unsupported
    }

    /// <summary>How a gradient's colours spread across the filled area.</summary>
    public enum PowerPointGradientType {
        /// <summary>Along a straight line at <see cref="PowerPointGradientFill.Angle"/>.</summary>
        Linear,
        /// <summary>In circles from the centre outwards.</summary>
        Circle,
        /// <summary>In rectangles from the centre outwards.</summary>
        Rectangle,
        /// <summary>Following the shape's outline from the centre outwards.</summary>
        Shape
    }

    /// <summary>
    ///     A fill for a shape, text box or table cell: <see cref="PowerPointSolidFill"/>, <see cref="PowerPointGradientFill"/>,
    ///     <see cref="PowerPointPatternFill"/>, <see cref="PowerPointPictureFill"/>, or <see cref="NoFill"/>.
    /// </summary>
    public abstract class PowerPointFill {
        private protected PowerPointFill() { }

        /// <summary>What the fill is.</summary>
        public abstract PowerPointFillKind Kind { get; }

        /// <summary>An explicit transparent fill that hides any inherited fill.</summary>
        public static PowerPointFill NoFill { get; } = new PowerPointKindFill(PowerPointFillKind.None);

        internal static PowerPointFill GroupFill { get; } = new PowerPointKindFill(PowerPointFillKind.Group);

        /// <summary>
        /// A copy of the fill element read from <see cref="Part"/>, written back unchanged, with the picture it shows, if
        /// any, so the fill can be restored after its image was removed.
        /// </summary>
        internal sealed class PowerPointPreservedFill : PowerPointFill {
            internal PowerPointPreservedFill(OfficeIMO.OpenXml.Internal.OfficeXmlNode source, OpenXml.PowerPointPartRef part,
                byte[]? image, string? imageContentType) {
                Source = source;
                Part = part;
                Image = image;
                ImageContentType = imageContentType;
            }
            public override PowerPointFillKind Kind => PowerPointFillKind.Unsupported;
            internal OfficeIMO.OpenXml.Internal.OfficeXmlNode Source { get; }
            internal OpenXml.PowerPointPartRef Part { get; }
            internal byte[]? Image { get; }
            internal string? ImageContentType { get; }
        }

        private sealed class PowerPointKindFill : PowerPointFill {
            private readonly PowerPointFillKind _kind;
            internal PowerPointKindFill(PowerPointFillKind kind) => _kind = kind;
            public override PowerPointFillKind Kind => _kind;
        }
    }

    /// <summary>A fill of one colour.</summary>
    public sealed class PowerPointSolidFill : PowerPointFill {
        /// <summary>Creates a solid fill. The colour's alpha sets its transparency.</summary>
        public PowerPointSolidFill(OfficeColor color) => Color = color;

        /// <inheritdoc />
        public override PowerPointFillKind Kind => PowerPointFillKind.Solid;

        /// <summary>The fill colour.</summary>
        public OfficeColor Color { get; }
    }

    /// <summary>One colour of a gradient and where it sits.</summary>
    public sealed class PowerPointGradientStop {
        /// <summary>Creates a gradient stop.</summary>
        /// <param name="position">Where the colour sits, from 0 (start) to 1 (end).</param>
        /// <param name="color">The colour; its alpha sets its transparency.</param>
        public PowerPointGradientStop(double position, OfficeColor color) {
            if (double.IsNaN(position) || position < 0D || position > 1D) {
                throw new ArgumentOutOfRangeException(nameof(position), "A gradient stop position is between 0 and 1.");
            }
            Position = position;
            Color = color;
        }

        /// <summary>Where the colour sits, from 0 (start) to 1 (end).</summary>
        public double Position { get; }

        /// <summary>The colour at this stop.</summary>
        public OfficeColor Color { get; }
    }

    /// <summary>A gradient fill of two or more colours.</summary>
    public sealed class PowerPointGradientFill : PowerPointFill {
        /// <summary>Creates a gradient fill.</summary>
        /// <param name="stops">The colours, at least two.</param>
        /// <param name="type">How the colours spread.</param>
        /// <param name="angle">For a linear gradient, the direction in degrees clockwise from left-to-right.</param>
        public PowerPointGradientFill(IEnumerable<PowerPointGradientStop> stops, PowerPointGradientType type = PowerPointGradientType.Linear, double angle = 0D)
            : this(stops, type, angle, default) {
        }

        internal PowerPointGradientFill(IEnumerable<PowerPointGradientStop> stops, PowerPointGradientType type, double angle,
            OfficeIMO.OpenXml.Internal.OfficeXmlNode source) {
            Source = source;
            ArgumentNullException.ThrowIfNull(stops);
            List<PowerPointGradientStop> list = stops.ToList();
            if (list.Count < 2) throw new ArgumentException("A gradient needs at least two stops.", nameof(stops));
            if (list.Any(stop => stop == null)) throw new ArgumentException("A gradient stop can't be null.", nameof(stops));
            if (double.IsNaN(angle) || double.IsInfinity(angle)) throw new ArgumentOutOfRangeException(nameof(angle));
            Stops = list.OrderBy(stop => stop.Position).ToList().AsReadOnly();
            Type = type;
            Angle = ((angle % 360D) + 360D) % 360D;
        }

        /// <summary>Creates a two-colour linear gradient.</summary>
        /// <param name="start">The colour at the start.</param>
        /// <param name="end">The colour at the end.</param>
        /// <param name="angle">The direction in degrees clockwise from left-to-right.</param>
        public static PowerPointGradientFill Linear(OfficeColor start, OfficeColor end, double angle = 0D) =>
            new(new[] { new PowerPointGradientStop(0D, start), new PowerPointGradientStop(1D, end) }, PowerPointGradientType.Linear, angle);

        /// <inheritdoc />
        public override PowerPointFillKind Kind => PowerPointFillKind.Gradient;

        // The fill element this was read from, whose scaling, focus and tile rectangle are kept when it is written back.
        internal OfficeIMO.OpenXml.Internal.OfficeXmlNode Source { get; }

        /// <summary>The colours in position order.</summary>
        public IReadOnlyList<PowerPointGradientStop> Stops { get; }

        /// <summary>How the colours spread.</summary>
        public PowerPointGradientType Type { get; }

        /// <summary>For a linear gradient, the direction in degrees clockwise from left-to-right, from 0 to 360.</summary>
        public double Angle { get; }

        /// <summary>Whether the gradient turns with the shape when it's rotated. Defaults to true, as PowerPoint writes it.</summary>
        public bool RotateWithShape { get; set; } = true;
    }

    /// <summary>A two-colour pattern fill.</summary>
    public sealed class PowerPointPatternFill : PowerPointFill {
        /// <summary>Creates a pattern fill.</summary>
        public PowerPointPatternFill(PowerPointPatternType pattern, OfficeColor foreground, OfficeColor background) {
            Pattern = pattern;
            Foreground = foreground;
            Background = background;
        }

        /// <inheritdoc />
        public override PowerPointFillKind Kind => PowerPointFillKind.Pattern;

        /// <summary>The pattern.</summary>
        public PowerPointPatternType Pattern { get; }

        /// <summary>The colour of the pattern's lines and dots.</summary>
        public OfficeColor Foreground { get; }

        /// <summary>The colour behind the pattern.</summary>
        public OfficeColor Background { get; }
    }

    /// <summary>A picture fill, stretched to the filled area or tiled across it.</summary>
    public sealed class PowerPointPictureFill : PowerPointFill {
        private readonly byte[] _image;

        /// <summary>Creates a picture fill from image bytes.</summary>
        /// <param name="image">The image: PNG, JPEG, GIF, BMP, TIFF, SVG or another format PowerPoint shows.</param>
        /// <param name="format">The image's format.</param>
        public PowerPointPictureFill(byte[] image, OfficeImageFormat format) {
            ArgumentNullException.ThrowIfNull(image);
            if (image.Length == 0) throw new ArgumentException("The image is empty.", nameof(image));
            _image = (byte[])image.Clone();
            Format = format;
            ContentType = PowerPointImageContentTypes.For(format);
        }

        internal PowerPointPictureFill(byte[] image, string contentType, bool tile, double transparency,
            OfficeIMO.OpenXml.Internal.OfficeXmlNode source = default) {
            _image = image;
            Source = source;
            ContentType = contentType;
            Tile = tile;
            Transparency = transparency;
        }

        /// <summary>Creates a picture fill from an image file, its format taken from the extension.</summary>
        public static PowerPointPictureFill FromFile(string path) {
            ArgumentNullException.ThrowIfNull(path);
            return new PowerPointPictureFill(File.ReadAllBytes(path), PowerPointImageFormatExtensions.FromImagePath(path));
        }

        /// <inheritdoc />
        public override PowerPointFillKind Kind => PowerPointFillKind.Picture;

        /// <summary>A copy of the image bytes.</summary>
        public byte[] ImageBytes => (byte[])_image.Clone();

        internal byte[] ImageBytesNoCopy => _image;

        // The fill element this was read from, whose crop and tile placement are kept when it is written back.
        internal OfficeIMO.OpenXml.Internal.OfficeXmlNode Source { get; }

        internal OfficeImageFormat? Format { get; }

        /// <summary>The image's content type, such as <c>image/png</c>.</summary>
        public string ContentType { get; }

        /// <summary>Whether the picture repeats across the area at its own size instead of stretching to fill it.</summary>
        public bool Tile { get; set; }

        /// <summary>The picture's transparency, from 0 (opaque) to 1 (invisible).</summary>
        public double Transparency { get; set; }
    }
}
