using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable image watermark rendered behind page content.
/// </summary>
internal sealed class PdfImageWatermark {
    private readonly OfficeImageInfo _info;
    private readonly PdfWriter.PdfImageStream? _preparedStream;
    private byte[] _data;
    private global::OfficeIMO.OfficeLength _width;
    private global::OfficeIMO.OfficeLength _height;
    private double _opacity = 0.16D;
    private double _rotationAngle;

    /// <summary>Creates an image watermark from raster bytes supported by OfficeIMO.Drawing.</summary>
    internal PdfImageWatermark(byte[] data, global::OfficeIMO.OfficeLength width, global::OfficeIMO.OfficeLength height) {
        Guard.NotNullOrEmpty(data, nameof(data));
        PdfDocument.PreparedImage prepared = PdfDocument.PrepareImageBytes(data);
        _info = prepared.Info;
        _data = prepared.Data;
        _preparedStream = prepared.PreparedStream;
        Width = width;
        Height = height;
    }

    /// <summary>Target watermark width in points.</summary>
    internal global::OfficeIMO.OfficeLength Width {
        get => _width;
        set {
            Guard.Positive(value.ToPoints(), nameof(Width));
            _width = value;
        }
    }

    /// <summary>Target watermark height in points.</summary>
    internal global::OfficeIMO.OfficeLength Height {
        get => _height;
        set {
            Guard.Positive(value.ToPoints(), nameof(Height));
            _height = value;
        }
    }

    /// <summary>Fill opacity from 0 to 1. Defaults to 0.16.</summary>
    internal double Opacity {
        get => _opacity;
        set {
            if (value < 0D || value > 1D || double.IsNaN(value) || double.IsInfinity(value)) {
                throw new System.ArgumentOutOfRangeException(nameof(Opacity), "PDF image watermark opacity must be a finite number between 0 and 1.");
            }

            _opacity = value;
        }
    }

    /// <summary>Rotation angle in degrees. Defaults to 0.</summary>
    internal double RotationAngle {
        get => _rotationAngle;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                throw new System.ArgumentOutOfRangeException(nameof(RotationAngle), "PDF image watermark rotation angle must be finite.");
            }

            _rotationAngle = value;
        }
    }

    internal byte[] DataSnapshot => (byte[])_data.Clone();
    internal OfficeImageInfo ImageInfo => _info;
    internal PdfWriter.PdfImageStream? PreparedStream => _preparedStream;

    private PdfImageWatermark(PdfImageWatermark source) {
        _info = source._info;
        _data = (byte[])source._data.Clone();
        _preparedStream = source._preparedStream;
        _width = source._width;
        _height = source._height;
        _opacity = source._opacity;
        _rotationAngle = source._rotationAngle;
        CenteredBetweenMargins = source.CenteredBetweenMargins;
    }

    /// <summary>Whether the picture is centered between the page margins instead of the edges of the page.</summary>
    internal (bool Across, bool Down) CenteredBetweenMargins { get; set; }

    /// <summary>Creates a deep copy of this watermark.</summary>
    internal PdfImageWatermark Clone() => new(this);
}
