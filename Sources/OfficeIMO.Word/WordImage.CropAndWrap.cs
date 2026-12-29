using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    private const string UseLocalDpiExtension = "{28A0092B-C50C-407E-A947-70E740481C1C}";
    private OfficeXmlNode PictureBlipFill => ImagePicture.Child(WordXml.Pic, "blipFill");
    private OfficeXmlNode SourceRectangle => PictureBlipFill.Child(WordXml.A, "srcRect");
    private OfficeXmlNode PictureNonVisual => ImagePicture.Child(WordXml.Pic, "nvPicPr").Child(WordXml.Pic, "cNvPicPr");
    private OfficeXmlNode PictureLocks => PictureNonVisual.Child(WordXml.A, "picLocks");

    /// <summary>Gets or sets the top source crop in thousandths of a percent.</summary>
    internal int? CropTopPercentage {
        get => SourceRectangle.Int32Attribute("t");
        set {
            _cropTop = value;
            SetSourceCrop("t", value);
        }
    }

    /// <summary>Gets or sets the bottom source crop in thousandths of a percent.</summary>
    internal int? CropBottomPercentage {
        get => SourceRectangle.Int32Attribute("b");
        set {
            _cropBottom = value;
            SetSourceCrop("b", value);
        }
    }

    /// <summary>Gets or sets the left source crop in thousandths of a percent.</summary>
    internal int? CropLeftPercentage {
        get => SourceRectangle.Int32Attribute("l");
        set {
            _cropLeft = value;
            SetSourceCrop("l", value);
        }
    }

    /// <summary>Gets or sets the right source crop in thousandths of a percent.</summary>
    internal int? CropRightPercentage {
        get => SourceRectangle.Int32Attribute("r");
        set {
            _cropRight = value;
            SetSourceCrop("r", value);
        }
    }

    private void SetSourceCrop(string name, int? value) {
        OfficeXmlNode picture = ImagePicture;
        if (picture.IsNone) return;
        OfficeXmlNode rectangle = SourceRectangle;
        if (rectangle.IsNone) {
            if (!value.HasValue) return;
            OfficeXmlNode fill = PictureBlipFill;
            if (fill.IsNone) {
                OfficeXmlNode following = picture.Child(WordXml.Pic, "spPr");
                if (following.IsNone) fill = Add(picture, WordXml.Pic, "blipFill");
                else fill = picture.InsertBefore(picture.CreateElement(WordXml.Pic, "blipFill"), following);
            }
            OfficeXmlNode first = fill.Child(WordXml.A, "blip");
            rectangle = first.IsNone ? fill.InsertBefore(fill.CreateElement(WordXml.A, "srcRect"), fill.FirstChild)
                : first.InsertAfterSelf(fill.CreateElement(WordXml.A, "srcRect"));
        }
        rectangle.SetInt32Attribute(name, value);
        if (!value.HasValue && !rectangle.HasAttributes && !rectangle.HasChildren()) rectangle.Remove();
        MarkImageChanged();
    }

    /// <summary>Gets or sets the modulated alpha (<c>a:alphaModFix</c>) as a transparency percentage from 0 to 100.</summary>
    internal int? Transparency {
        get => ImageBlipNode.Child(WordXml.A, "alphaModFix").Int32Attribute("amt") is int amount ? (100000 - amount) / 1000 : null;
        set {
            if (value is < 0 or > 100)
                throw new ArgumentOutOfRangeException(nameof(value), "Transparency must be between 0 and 100.");
            OfficeXmlNode blip = ImageBlipNode;
            if (blip.IsNone) return;
            OfficeXmlNode alpha = blip.Child(WordXml.A, "alphaModFix");
            if (value.HasValue) {
                if (alpha.IsNone) alpha = Add(blip, WordXml.A, "alphaModFix");
                alpha.SetInt32Attribute("amt", 100000 - value.Value * 1000);
            } else if (!alpha.IsNone) alpha.Remove();
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets the image's text wrapping.</summary>
    public WordTextWrapping? WrapText {
        get => WordWrapTextImage.Read(ImageDrawingNode);
        set {
            WordWrapTextImage.Write(ImageDrawingNode, value, nullAllowedOnInline: true);
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets the DrawingML anchor stacking order.</summary>
    public uint ZOrder {
        get => ImageDrawingNode.Child(WordXml.Wp, "anchor").UInt32Attribute("relativeHeight") ?? 0U;
        set {
            OfficeXmlNode anchor = ImageDrawingNode.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone) return;
            anchor.SetUInt32Attribute("relativeHeight", value);
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets how the image fills its bounding box.</summary>
    public WordImageFillMode FillMode {
        get {
            OfficeXmlNode fill = PictureBlipFill;
            if (fill.IsNone) return _fillMode;
            OfficeXmlNode tile = fill.Child(WordXml.A, "tile");
            if (!tile.IsNone) return _fillMode = tile.Attribute("algn") == "ctr" ? WordImageFillMode.Center : WordImageFillMode.Tile;
            OfficeXmlNode stretch = fill.Child(WordXml.A, "stretch");
            return _fillMode = !stretch.IsNone && stretch.Child(WordXml.A, "fillRect").IsNone
                ? WordImageFillMode.Fit : WordImageFillMode.Stretch;
        }
        set {
            _fillMode = value;
            OfficeXmlNode fill = PictureBlipFill;
            if (fill.IsNone) return;
            if (value is WordImageFillMode.Stretch or WordImageFillMode.Fit) {
                fill.RemoveChildren(WordXml.A, "tile");
                OfficeXmlNode stretch = fill.Child(WordXml.A, "stretch");
                if (stretch.IsNone) stretch = Add(fill, WordXml.A, "stretch");
                if (value == WordImageFillMode.Fit) stretch.RemoveChildren(WordXml.A, "fillRect");
                else if (stretch.Child(WordXml.A, "fillRect").IsNone) Add(stretch, WordXml.A, "fillRect");
            } else if (value is WordImageFillMode.Tile or WordImageFillMode.Center) {
                fill.RemoveChildren(WordXml.A, "stretch");
                OfficeXmlNode tile = fill.Child(WordXml.A, "tile");
                if (tile.IsNone) tile = Add(fill, WordXml.A, "tile");
                tile.SetAttribute("algn", value == WordImageFillMode.Center ? "ctr" : null);
            }
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets whether rendering uses the image's local DPI setting.</summary>
    public bool? UseLocalDpi {
        get {
            OfficeXmlNode entry = GetDpiEntry(ImageBlipNode.Child(WordXml.A, "extLst"));
            return _useLocalDpi = WordXml.ParseBoolean(entry.Attribute("val"));
        }
        set {
            _useLocalDpi = value;
            OfficeXmlNode blip = ImageBlipNode;
            if (blip.IsNone) return;
            OfficeXmlNode extensions = blip.Child(WordXml.A, "extLst");
            OfficeXmlNode dpi = GetDpiEntry(extensions);
            if (!value.HasValue) {
                if (!dpi.IsNone) {
                    dpi.Remove();
                    MarkImageChanged();
                }
                return;
            }
            if (dpi.IsNone) {
                if (extensions.IsNone) extensions = Add(blip, WordXml.A, "extLst");
                OfficeXmlNode extension = FindImageExtension(extensions, UseLocalDpiExtension);
                if (extension.IsNone) {
                    extension = Add(extensions, WordXml.A, "ext");
                    extension.SetAttribute("uri", UseLocalDpiExtension);
                }
                dpi = extension.Append(extension.CreateElement(WordXml.A14, "useLocalDpi", "a14"));
                dpi.DeclareNamespace("a14", WordXml.A14);
            }
            dpi.SetAttribute("val", XmlBoolean(value));
            MarkImageChanged();
        }
    }

    private static OfficeXmlNode FindImageExtension(OfficeXmlNode extensions, string uri) =>
        extensions.Elements(WordXml.A, "ext").FirstOrDefault(extension => string.Equals(extension.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase));

    private static OfficeXmlNode GetDpiEntry(OfficeXmlNode extensions) =>
        FindImageExtension(extensions, UseLocalDpiExtension).Elements(WordXml.A14, "useLocalDpi").FirstOrDefault();

    /// <summary>Gets or sets whether resizing is relative to the picture's original size.</summary>
    public bool? PreferRelativeResize {
        get => _preferRelativeResize = WordXml.ParseBoolean(PictureNonVisual.Attribute("preferRelativeResize"));
        set {
            _preferRelativeResize = value;
            OfficeXmlNode picture = ImagePicture;
            if (picture.IsNone) return;
            OfficeXmlNode outer = picture.GetOrPrependChild(WordXml.Pic, "nvPicPr");
            OfficeXmlNode nonVisual = PictureNonVisual;
            if (nonVisual.IsNone && value.HasValue) nonVisual = Add(outer, WordXml.Pic, "cNvPicPr");
            if (!nonVisual.IsNone) nonVisual.SetAttribute("preferRelativeResize", XmlBoolean(value));
            MarkImageChanged();
        }
    }

    /// <summary>Gets or sets whether the aspect ratio is locked.</summary>
    public bool? NoChangeAspect {
        get => _noChangeAspect = WordXml.ParseBoolean(PictureLocks.Attribute("noChangeAspect"));
        set {
            _noChangeAspect = value;
            SetPictureLock("noChangeAspect", value);
        }
    }

    /// <summary>Gets or sets whether cropping is locked.</summary>
    public bool? NoCrop {
        get => _noCrop = WordXml.ParseBoolean(PictureLocks.Attribute("noCrop"));
        set {
            _noCrop = value;
            SetPictureLock("noCrop", value);
        }
    }

    /// <summary>Gets or sets whether moving is locked.</summary>
    public bool? NoMove {
        get => _noMove = WordXml.ParseBoolean(PictureLocks.Attribute("noMove"));
        set {
            _noMove = value;
            SetPictureLock("noMove", value);
        }
    }

    /// <summary>Gets or sets whether resizing is locked.</summary>
    public bool? NoResize {
        get => _noResize = WordXml.ParseBoolean(PictureLocks.Attribute("noResize"));
        set {
            _noResize = value;
            SetPictureLock("noResize", value);
        }
    }

    /// <summary>Gets or sets whether rotation is locked.</summary>
    public bool? NoRot {
        get => _noRotation = WordXml.ParseBoolean(PictureLocks.Attribute("noRot"));
        set {
            _noRotation = value;
            SetPictureLock("noRot", value);
        }
    }

    /// <summary>Gets or sets whether selection is locked.</summary>
    public bool? NoSelect {
        get => _noSelection = WordXml.ParseBoolean(PictureLocks.Attribute("noSelect"));
        set {
            _noSelection = value;
            SetPictureLock("noSelect", value);
        }
    }

    private void SetPictureLock(string name, bool? value) {
        OfficeXmlNode picture = ImagePicture;
        if (picture.IsNone) return;
        OfficeXmlNode outer = picture.GetOrPrependChild(WordXml.Pic, "nvPicPr");
        OfficeXmlNode properties = PictureNonVisual;
        if (properties.IsNone) properties = Add(outer, WordXml.Pic, "cNvPicPr");
        OfficeXmlNode locks = PictureLocks;
        if (locks.IsNone) locks = Add(properties, WordXml.A, "picLocks");
        locks.SetAttribute(name, XmlBoolean(value));
        MarkImageChanged();
    }

    private static OfficeXmlNode Add(OfficeXmlNode parent, int ns, string name) =>
        WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(ns, name));
}
