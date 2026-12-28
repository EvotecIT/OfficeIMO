using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>
/// Lazily materialized binary data associated with a OneNote image, file, recording, or ink object.
/// </summary>
public sealed class OneNoteBinaryPayload {
    private readonly byte[]? _bytes;
    private readonly int _offset;
    private readonly bool _shared;
    private readonly Func<Stream>? _streamFactory;

    private OneNoteBinaryPayload(byte[]? bytes, Func<Stream>? streamFactory, long? length) {
        _bytes = bytes;
        _streamFactory = streamFactory;
        Length = length;
    }

    private OneNoteBinaryPayload(byte[] bytes, int offset, int count) {
        _bytes = bytes;
        _offset = offset;
        _shared = true;
        Length = count;
    }

    /// <summary>Payload length when known without opening the stream.</summary>
    public long? Length { get; }

    /// <summary>Creates an independently owned payload by copying a byte array.</summary>
    public static OneNoteBinaryPayload FromBytes(byte[] bytes) {
        ArgumentNullException.ThrowIfNull(bytes);
        var copy = new byte[bytes.Length];
        Buffer.BlockCopy(bytes, 0, copy, 0, bytes.Length);
        return new OneNoteBinaryPayload(copy, null, copy.LongLength);
    }

    internal static OneNoteBinaryPayload FromOwnedBytes(byte[] bytes) {
        ArgumentNullException.ThrowIfNull(bytes);
        return new OneNoteBinaryPayload(bytes, null, bytes.LongLength);
    }

    // Shares a range of a buffer the reader owns and never changes, so decoded values don't need their own copies.
    internal static OneNoteBinaryPayload FromOwnedRange(byte[] bytes, int offset, int count) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (offset < 0 || count < 0 || offset > bytes.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        return new OneNoteBinaryPayload(bytes, offset, count);
    }

    /// <summary>
    /// Creates a lazy payload. The factory must return a new readable stream for every call.
    /// </summary>
    public static OneNoteBinaryPayload FromStreamFactory(Func<Stream> streamFactory, long? length = null) {
        ArgumentNullException.ThrowIfNull(streamFactory);
        if (length.HasValue && length.Value < 0) throw new ArgumentOutOfRangeException(nameof(length));
        return new OneNoteBinaryPayload(null, streamFactory, length);
    }

    /// <summary>Opens a new readable stream for the payload.</summary>
    public Stream OpenRead() {
        if (_bytes != null) {
            int count = (int)Length!.Value;
            // .NET Framework's MemoryStream.Seek reports buffer-absolute positions for a nonzero start index,
            // so a range past the start of a shared buffer gets its own copy.
            if (_offset != 0) return new MemoryStream(ToBytes(int.MaxValue), false);
            // A shared buffer also backs other values, so its stream must not hand out the array.
            return new MemoryStream(_bytes, 0, count, false, !_shared);
        }

        Stream stream = _streamFactory!();
        if (stream == null) throw new InvalidOperationException("The OneNote payload stream factory returned null.");
        if (!stream.CanRead) {
            stream.Dispose();
            throw new InvalidOperationException("The OneNote payload stream factory returned a non-readable stream.");
        }
        return stream;
    }

    /// <summary>Materializes a defensive copy of the payload with a caller-provided size bound.</summary>
    public byte[] ToBytes(long maxBytes) =>
        ToArray(maxBytes, static () => new IOException("The OneNote payload exceeds the requested materialization limit."));

    /// <summary>Copies the payload for a writer, whose limit is the size of its output.</summary>
    internal byte[] ToOutputArray(long maxOutputBytes) =>
        ToArray(maxOutputBytes, () => OfficeIMO.Core.Internal.OfficeOutputLimit.Create("A OneNote payload exceeds MaxOutputBytes.", maxOutputBytes));

    private byte[] ToArray(long maxBytes, Func<Exception> exceeded) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maxBytes, 1);
        if (Length.HasValue && Length.Value > maxBytes) {
            throw exceeded();
        }

        if (_bytes != null) {
            var copy = new byte[(int)Length!.Value];
            Buffer.BlockCopy(_bytes, _offset, copy, 0, copy.Length);
            return copy;
        }

        using (Stream stream = OpenRead())
        using (var output = new MemoryStream()) {
            var buffer = new byte[64 * 1024];
            long total = 0;
            while (true) {
                int read = stream.Read(buffer, 0, buffer.Length);
                if (read <= 0) break;
                total += read;
                if (total > maxBytes) throw exceeded();
                output.Write(buffer, 0, read);
            }
            return output.ToArray();
        }
    }
}

/// <summary>
/// Base class for OneNote elements backed by binary payloads.
/// </summary>
[PowerForge.Fluent.Fluent]
public abstract class OneNoteBinaryElement : OneNoteElement {
    /// <summary>Original or synthesized file name.</summary>
    public string? FileName { get; set; }

    /// <summary>Media type when known.</summary>
    public string? MediaType { get; set; }

    /// <summary>Lazy payload handle.</summary>
    public OneNoteBinaryPayload? Bytes { get; set; }

    internal OneNoteExtendedGuid? PayloadObjectId { get; set; }
    internal Guid? PayloadFileDataId { get; set; }
    internal string? PayloadFileExtension { get; set; }
}

/// <summary>
/// An image placed on a page or in an outline.
/// </summary>
public sealed class OneNoteImage : OneNoteBinaryElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Image;

    /// <summary>Alternative text.</summary>
    public string? AltText { get; set; }

    /// <summary>Source path recorded by OneNote.</summary>
    public string? SourcePath { get; set; }

    /// <summary>Optional hyperlink associated with the image.</summary>
    public string? Hyperlink { get; set; }

    /// <summary>Optical-character-recognition text stored with the image.</summary>
    public string? OcrText { get; set; }

    /// <summary>LCID used for image optical-character recognition.</summary>
    public uint? OcrLanguageId { get; set; }

    /// <summary>Displayed printout page number when the image represents a printed page.</summary>
    public uint? DisplayedPageNumber { get; set; }

    /// <summary>Whether the image is directly placed as a page background.</summary>
    public bool? IsBackground { get; set; }

    /// <summary>Whether the displayed size was explicitly selected by the user.</summary>
    public bool? SizeSetByUser { get; set; }

    /// <summary>Native upload-state value for source compatibility.</summary>
    public uint? UploadState { get; set; }

    internal double? WidthHalfInches { get; set; }

    /// <summary>Original image width, stored by the MS-ONE <c>PictureWidth</c> property in half-inches.</summary>
    public OfficeLength? Width { get => OneNoteUnits.FromHalfInches(WidthHalfInches); set => WidthHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? HeightHalfInches { get; set; }

    /// <summary>Original image height, stored by the MS-ONE <c>PictureHeight</c> property in half-inches.</summary>
    public OfficeLength? Height { get => OneNoteUnits.FromHalfInches(HeightHalfInches); set => HeightHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal OneNoteExtendedGuid? PictureContainerObjectId { get; set; }
    internal OneNoteExtendedGuid? WebPictureContainerObjectId { get; set; }
    internal bool PayloadUsesWebPictureContainer { get; set; }
}

/// <summary>
/// A file embedded in a OneNote page.
/// </summary>
public sealed class OneNoteEmbeddedFile : OneNoteBinaryElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.EmbeddedFile;

    /// <summary>Picture OneNote shows for the attachment on the page, when one is stored.</summary>
    public OneNoteImage? Icon { get; set; }

    /// <summary>Original source path recorded by OneNote.</summary>
    public string? SourcePath { get; set; }
}

/// <summary>
/// Ink or handwriting content preserved from a OneNote page.
/// </summary>
public sealed class OneNoteInk : OneNoteBinaryElement {
    internal OneNoteExtendedGuid? InkDataObjectId { get; set; }
    internal IDictionary<OfficeInkStroke, OneNoteExtendedGuid> StrokeObjectIds { get; } = new Dictionary<OfficeInkStroke, OneNoteExtendedGuid>();
    internal IDictionary<OfficeInkStroke, OneNoteExtendedGuid> StrokePropertyObjectIds { get; } = new Dictionary<OfficeInkStroke, OneNoteExtendedGuid>();
    internal IDictionary<OfficeInkStroke, OfficeInkStroke> PreservedNativeStrokeSnapshots { get; } = new Dictionary<OfficeInkStroke, OfficeInkStroke>();
    internal IDictionary<OfficeInkStroke, OfficeInkStroke> PreservedNestedStrokeSnapshots { get; } = new Dictionary<OfficeInkStroke, OfficeInkStroke>();
    internal IList<OneNoteExtendedGuid> PreservedStrokeObjectIds { get; } = new List<OneNoteExtendedGuid>();
    internal IList<OneNoteExtendedGuid> PreservedChildContainerIds { get; } = new List<OneNoteExtendedGuid>();
    internal byte[]? PreservedInkBoundingBox { get; set; }
    internal double PreservedInkScaleX { get; set; } = 1D;
    internal double PreservedInkScaleY { get; set; } = 1D;

    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Ink;

    /// <summary>Decoded, editable strokes in the reusable Drawing-owned ink model.</summary>
    public OfficeInkDocument Ink { get; } = new OfficeInkDocument();

    /// <summary>Decoded strokes in paint order.</summary>
    public IReadOnlyList<OfficeInkStroke> Strokes => Ink.Strokes;

    /// <summary>
    /// Renders the strokes to a standalone SVG document cropped to the ink bounds, measured in points.
    /// Stroke color, width, pen tip, pressure, and highlighter transparency are kept.
    /// </summary>
    /// <param name="options">Optional ink rendering settings.</param>
    /// <returns>SVG markup, or an empty SVG document when the ink has no strokes.</returns>
    public string ToSvg(OfficeInkRenderOptions? options = null) {
        var scaled = new OfficeInkDocument();
        OfficeTransform scale = OfficeTransform.Scale(OneNotePageRenderer.PointsPerHalfInch, OneNotePageRenderer.PointsPerHalfInch);
        foreach (OfficeInkStroke stroke in Strokes) {
            OfficeInkStroke clone = stroke.Clone();
            clone.Transform = (clone.Transform ?? OfficeTransform.Identity).Then(scale);
            scaled.Add(clone);
        }
        OfficeInkBounds bounds = scaled.GetBounds();
        if (bounds.IsEmpty) return OfficeDrawingSvgExporter.ToSvg(new OfficeDrawing(1D, 1D));
        const double Padding = 1D;
        var drawing = new OfficeDrawing(Math.Max(1D, bounds.Width + Padding * 2D), Math.Max(1D, bounds.Height + Padding * 2D));
        OfficeInkRenderer.AddToDrawing(drawing, scaled, Padding - bounds.X, Padding - bounds.Y, options);
        return OfficeDrawingSvgExporter.ToSvg(drawing);
    }
}

/// <summary>
/// Mathematical content and its best available projections.
/// </summary>
public sealed class OneNoteMath : OneNoteElement {
    internal OneNoteExtendedGuid? ContentObjectId { get; set; }

    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Math;

    /// <summary>Structured, editable mathematical content owned by OfficeIMO.Drawing.</summary>
    [PowerForge.Fluent.NoFluent]
    public OfficeMathExpression? Expression { get; set; }

    /// <summary>Plain-text mathematical projection.</summary>
    public string? Text { get; set; }

    /// <summary>MathML projection when available.</summary>
    public string? MathMl { get; set; }

    /// <summary>LaTeX projection when available.</summary>
    public string? Latex { get; set; }

    /// <summary>Raw mathematical payload preserved for loss-aware writing.</summary>
    public OneNoteBinaryPayload? RawBytes { get; set; }

    /// <summary>Assigns a structured expression and refreshes its portable projections.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal OneNoteMath SetExpression(OfficeMathExpression expression, bool populateProjections = true) {
        Expression = expression ?? throw new ArgumentNullException(nameof(expression));
        Text = expression.ToPlainText();
        if (populateProjections) {
            MathMl = OfficeMathMarkup.ToMathMl(expression);
            Latex = OfficeMathMarkup.ToLatex(expression);
        }
        return this;
    }

    /// <summary>Returns the structured expression or derives it from MathML, LaTeX, or plain text. LaTeX that the math engine
    /// doesn't support stands as the plain text, or as its source when there is none.</summary>
    public OfficeMathExpression GetExpression() {
        if (Expression != null) return Expression;
        if (!string.IsNullOrWhiteSpace(MathMl)) return OfficeMathMarkup.FromMathMl(MathMl!);
        if (!string.IsNullOrWhiteSpace(Latex)) {
            try {
                return OfficeMathMarkup.FromLatex(Latex!);
            } catch (FormatException exception) when (exception is not OfficeMathParseException) {
                return OfficeMath.Text(string.IsNullOrWhiteSpace(Text) ? Latex! : Text!);
            }
        }
        return OfficeMath.Text(Text ?? string.Empty);
    }
}

/// <summary>
/// Audio or video content referenced by a page.
/// </summary>
public sealed class OneNoteMedia : OneNoteBinaryElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Media;

    /// <summary>Recording duration when known.</summary>
    public TimeSpan? Duration { get; set; }

    /// <summary>Recording identity when known.</summary>
    public Guid? RecordingId { get; set; }

    /// <summary>Whether the recording contains audio or video.</summary>
    public OneNoteMediaKind RecordingKind { get; set; }

    /// <summary>Original source path recorded by OneNote.</summary>
    public string? SourcePath { get; set; }
}

/// <summary>OneNote recording media classification.</summary>
public enum OneNoteMediaKind {
    /// <summary>The recording kind is unavailable.</summary>
    Unknown = 0,
    /// <summary>An audio recording.</summary>
    Audio = 1,
    /// <summary>A video recording.</summary>
    Video = 2
}
