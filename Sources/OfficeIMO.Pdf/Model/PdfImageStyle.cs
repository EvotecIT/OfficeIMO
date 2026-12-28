using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable image placement and rhythm style.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfImageStyle {
    private OfficeAlignment _align = OfficeAlignment.Start;
    private OfficeImageFit _fit = OfficeImageFit.Stretch;
    private OfficeClipPath? _clipPath;
    private OfficeImageSourceCrop _crop;
    private global::OfficeIMO.OfficeLength _spacingBefore;
    private global::OfficeIMO.OfficeLength _spacingAfter;
    private double _rotation;
    private string? _alternativeText;

    /// <summary>Image alignment within the current content frame.</summary>
    public OfficeAlignment Alignment {
        get => Guard.LeftCenterRightAlign(_align, nameof(Alignment), "Image");
        set {
            Guard.LeftCenterRightAlign(value, nameof(Alignment), "Image");
            _align = value;
        }
    }
    /// <summary>The alignment as authored: Start and End follow the content direction.</summary>
    internal OfficeAlignment LogicalAlignment => _align;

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

    /// <summary>Source crop, as fractions of the original image edges, applied before fitting the image into the target box. The default crops nothing.</summary>
    public OfficeImageSourceCrop Crop {
        get => _crop;
        set {
            if (!value.HasVisibleSourceArea) {
                throw new System.ArgumentOutOfRangeException(nameof(Crop), "Image source crop must leave a visible source area.");
            }

            _crop = value;
        }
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

    /// <summary>Clockwise image rotation in degrees.</summary>
    public double Rotation {
        get => _rotation;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                throw new System.ArgumentOutOfRangeException(nameof(Rotation), "PDF image rotation must be finite.");
            }

            _rotation = value;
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

    /// <summary>
    /// Shadow behind the visible picture area, or null for none. Pictures inside a line of text, headers and footers draw none.
    /// Offsets, blur and spread are in points; positive offsets move the shadow right and down, and a negative spread makes it smaller
    /// than the picture. It takes no room in the layout and moves no page break.
    /// </summary>
    public OfficeIMO.Drawing.OfficeShadow? Shadow { get; set; }

    /// <summary>A line around the visible picture area, outside it, or null for none. It takes no room in the layout.</summary>
    internal PdfImageOutline? Outline { get; set; }

    /// <summary>Draws the shadow only for a picture without transparent parts, whose shadow has the form of its frame.</summary>
    internal bool ShadowNeedsOpaquePicture { get; set; }

    /// <summary>Creates a copy of this image style.</summary>
    public PdfImageStyle Clone() {
        return new PdfImageStyle {
            Alignment = _align,
            Fit = Fit,
            ClipPath = _clipPath,
            Crop = _crop,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            KeepWithNext = KeepWithNext,
            ScaleDownToFit = ScaleDownToFit,
            Rotation = Rotation,
            HorizontalFlip = HorizontalFlip,
            VerticalFlip = VerticalFlip,
            AltText = AltText,
            Shadow = Shadow,
            Outline = Outline,
            ShadowNeedsOpaquePicture = ShadowNeedsOpaquePicture
        };
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
