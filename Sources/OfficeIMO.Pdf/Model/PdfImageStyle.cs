using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable image placement and rhythm style.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfImageStyle {
    private OfficeAlignment _align = OfficeAlignment.Left;
    private OfficeImageFit _fit = OfficeImageFit.Stretch;
    private OfficeClipPath? _clipPath;
    private PdfImageSourceCrop? _sourceCrop;
    private global::OfficeIMO.OfficeLength _spacingBefore;
    private global::OfficeIMO.OfficeLength _spacingAfter;
    private double _rotationAngle;
    private string? _alternativeText;

    /// <summary>Image alignment within the current content frame.</summary>
    public OfficeAlignment Alignment {
        get => _align;
        set {
            value = Guard.LeftCenterRightAlign(value, nameof(Alignment), "Image");
            _align = value;
        }
    }

    /// <summary>How the image is fitted inside its target box.</summary>
    public OfficeImageFit Fit {
        get => _fit;
        set {
            PdfDocument.ValidateImageFit(value, nameof(Fit));
            _fit = value;
        }
    }

    /// <summary>Optional clipping path applied inside the image target box.</summary>
    public OfficeClipPath? ClipPath {
        get => _clipPath?.Clone();
        set => _clipPath = value?.Clone();
    }

    /// <summary>Optional source crop applied before fitting the image into the target box.</summary>
    public PdfImageSourceCrop? SourceCrop {
        get => _sourceCrop?.Clone();
        set => _sourceCrop = value?.Clone();
    }

    /// <summary>Vertical space before the image in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingBefore), "Image spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }

    /// <summary>Vertical space after the image in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingAfter), "Image spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }

    /// <summary>Moves the image to the next page with the first visible part of the following block when they fit together.</summary>
    public bool KeepWithNext { get; set; }

    /// <summary>When true, oversized flow images are proportionally reduced to fit the current page or column frame.</summary>
    public bool ScaleDownToFit { get; set; }

    /// <summary>Clockwise image rotation angle in degrees.</summary>
    public double RotationAngle {
        get => _rotationAngle;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                throw new System.ArgumentOutOfRangeException(nameof(RotationAngle), "PDF image rotation angle must be finite.");
            }

            _rotationAngle = value;
        }
    }

    /// <summary>Mirrors the cropped image horizontally about its destination frame center before rotation.</summary>
    public bool HorizontalFlip { get; set; }

    /// <summary>Mirrors the cropped image vertically about its destination frame center before rotation.</summary>
    public bool VerticalFlip { get; set; }

    /// <summary>Optional alternate text for meaningful generated images.</summary>
    public string? AltText {
        get => _alternativeText;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(AltText));
            }

            _alternativeText = value;
        }
    }

    /// <summary>Creates a copy of this image style.</summary>
    public PdfImageStyle Clone() {
        return new PdfImageStyle {
            Alignment = Alignment,
            Fit = Fit,
            ClipPath = _clipPath,
            SourceCrop = _sourceCrop,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            KeepWithNext = KeepWithNext,
            ScaleDownToFit = ScaleDownToFit,
            RotationAngle = RotationAngle,
            HorizontalFlip = HorizontalFlip,
            VerticalFlip = VerticalFlip,
            AltText = AltText
        };
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
