using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    [PowerForge.Fluent.Fluent]
    public abstract partial class PowerPointShape {
        // The children of a:ln in sequence order.
        private static readonly OfficeXmlChildOrder OutlineOrder = new(
            new[] { D, D, D, D, D, D, D, D, D, D, D, D },
            new[] { "noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst" },
            new[] { 0, 0, 0, 0, 1, 1, 2, 2, 2, 3, 4, 5 });

        /// <summary>
        ///     Gets or sets the local stroke (outline) color, retaining native theme slots and opacity.
        /// </summary>
        public OfficeColor? StrokeColor {
            get => PowerPointDrawingColor.Read(GetOutline().Child(D, "solidFill"));
            set {
                OfficeTheme? theme = PowerPointDrawingColor.NeedsTheme(value) ? PowerPointDrawingColor.ThemeFor(OwnerPartRef, OwnerSlide) : null;
                OfficeXmlNode outline = GetOutline(create: value != null);
                if (outline.IsNone) return;
                if (value == null) {
                    outline.Remove();
                } else {
                    RemoveFillChoiceChildren(outline);
                    outline.InsertOrdered(PowerPointDrawingColor.CreateFill(outline, value.Value, theme), OutlineOrder);
                }
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>
        ///     Gets or sets the stroke opacity, from 0 (fully transparent) to 1 (opaque). Null when the stroke sets none.
        /// </summary>
        public double? StrokeOpacity {
            get {
                OfficeXmlNode outline = GetOutline();
                if (!outline.IsNone && HasExplicitFillChoice(outline)) {
                    List<OfficeXmlNode> localColors = FillColorChoices(outline);
                    if (localColors.Count == 0) return null;
                    int? localAlpha = AlphaOf(localColors[0]);
                    if (localAlpha == null || localColors.Any(color => AlphaOf(color) != localAlpha)) return null;
                    return localAlpha.Value / 100000D;
                }
                int? alpha = AlphaOf(ShapeStyleLineColorChoice(createPlaceholder: false));
                return alpha == null ? null : alpha.Value / 100000D;
            }
            set => SetOutlineOpacity(value);
        }

        /// <summary>
        ///     Gets or sets the stroke width.
        /// </summary>
        public OfficeLength? StrokeWidth {
            get {
                int? width = GetOutline().Int32Attribute("w");
                return width != null ? OfficeLength.Emus(width.Value) : null;
            }
            set {
                int? drawingWidth = value == null ? null : ToDrawingLineWidth(value.Value, nameof(value));
                OfficeXmlNode outline = GetOutline(create: value != null);
                if (outline.IsNone) return;
                if (value == null) {
                    outline.RemoveAttribute("w");
                    if (outline.FirstChild.IsNone) outline.Remove();
                } else {
                    outline.SetInt32Attribute("w", drawingWidth!.Value);
                }
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>Validates a physical width before any DrawingML is changed.</summary>
        internal static int ToDrawingLineWidth(OfficeLength width, string parameterName) {
            long emus = width.ToEmus();
            if (emus < 0L || emus > 20116800L) {
                throw new ArgumentOutOfRangeException(parameterName,
                    "Outline width must be representable by DrawingML (0 through 1584 points).");
            }
            return checked((int)emus);
        }

        internal static int ToDrawingLineWidth(double widthPoints, string parameterName) {
            const int maximumDrawingLineWidth = 20116800;
            double emus = Math.Round(widthPoints * EmusPerPoint);
            if (double.IsNaN(emus) || double.IsInfinity(emus) || emus < 0D || emus > maximumDrawingLineWidth) {
                throw new ArgumentOutOfRangeException(parameterName,
                    "Outline width must be representable by DrawingML (0 through 1584 points).");
            }
            return checked((int)emus);
        }

        /// <summary>
        ///     Gets or sets the stroke dash style. Null when the stroke sets none and inherits it.
        /// </summary>
        public OfficeStrokeDashStyle? StrokeDashStyle {
            get => PowerPointStrokeDash.Parse(GetOutline().Child(D, "prstDash").Attribute("val"));
            set {
                OfficeXmlNode outline = GetOutline(create: value != null);
                if (outline.IsNone) return;
                OfficeXmlNode dash = outline.Child(D, "prstDash");
                if (value == null) {
                    if (!dash.IsNone) dash.Remove();
                } else {
                    if (dash.IsNone) dash = outline.InsertOrdered(outline.CreateElement(D, "prstDash"), OutlineOrder);
                    dash.SetAttribute("val", PowerPointStrokeDash.ToToken(value.Value));
                }
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>Draws the outline in dashes and gaps given as multiples of its width, with the caps and corners of <paramref name="style"/>.</summary>
        internal void SetStrokePattern(OfficeShape style, IReadOnlyList<double>? dashes) {
            OfficeXmlNode outline = GetOutline(create: true);
            if (outline.IsNone) return;
            PowerPointSlide.ApplyCustomGeometryLineCapAndJoin(outline, style);
            if (dashes is { Count: > 1 }) {
                outline.RemoveChildren(D, "prstDash");
                outline.RemoveChildren(D, "custDash");
                OfficeXmlNode custom = outline.InsertOrdered(outline.CreateElement(D, "custDash"), OutlineOrder);
                for (int index = 0; index + 1 < dashes.Count; index += 2) {
                    OfficeXmlNode stop = custom.Append(custom.CreateElement(D, "ds"));
                    stop.SetInt32Attribute("d", Share(dashes[index]));
                    stop.SetInt32Attribute("sp", Share(dashes[index + 1]));
                }
            }
            OwnerPartRef.MarkEdited();

            static int Share(double value) => (int)Math.Round(Math.Min(20000D, Math.Max(0D, value)) * 100000D);
        }

        /// <summary>Gets or sets the arrowhead at the start of a line or connector. Null when the stroke sets none.</summary>
        public OfficeLineMarkerKind? StartArrow {
            get => ReadLineEnd("headEnd", "type", out OfficeLineMarkerKind kind) ? kind : null;
            set => SetLineEnd("headEnd", "type", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the arrowhead at the end of a line or connector. Null when the stroke sets none.</summary>
        public OfficeLineMarkerKind? EndArrow {
            get => ReadLineEnd("tailEnd", "type", out OfficeLineMarkerKind kind) ? kind : null;
            set => SetLineEnd("tailEnd", "type", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the width of the start arrowhead. Null when it takes the default.</summary>
        public OfficeLineMarkerSize? StartArrowWidth {
            get => ReadLineEnd("headEnd", "w", out OfficeLineMarkerSize size) ? size : null;
            set => SetLineEnd("headEnd", "w", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the length of the start arrowhead. Null when it takes the default.</summary>
        public OfficeLineMarkerSize? StartArrowLength {
            get => ReadLineEnd("headEnd", "len", out OfficeLineMarkerSize size) ? size : null;
            set => SetLineEnd("headEnd", "len", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the width of the end arrowhead. Null when it takes the default.</summary>
        public OfficeLineMarkerSize? EndArrowWidth {
            get => ReadLineEnd("tailEnd", "w", out OfficeLineMarkerSize size) ? size : null;
            set => SetLineEnd("tailEnd", "w", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the length of the end arrowhead. Null when it takes the default.</summary>
        public OfficeLineMarkerSize? EndArrowLength {
            get => ReadLineEnd("tailEnd", "len", out OfficeLineMarkerSize size) ? size : null;
            set => SetLineEnd("tailEnd", "len", value?.ToOpenXmlToken());
        }

        private bool ReadLineEnd(string localName, string attribute, out OfficeLineMarkerKind kind) {
            kind = default;
            return GetOutline().Child(D, localName).Attribute(attribute) is { } token
                && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out kind);
        }

        private bool ReadLineEnd(string localName, string attribute, out OfficeLineMarkerSize size) {
            size = default;
            return GetOutline().Child(D, localName).Attribute(attribute) is { } token
                && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out size);
        }

        // Sets one attribute of a:headEnd or a:tailEnd; the element goes once it sets nothing.
        private void SetLineEnd(string localName, string attribute, string? token) {
            OfficeXmlNode outline = GetOutline(create: token != null);
            if (outline.IsNone) return;
            OfficeXmlNode end = outline.Child(D, localName);
            if (token == null) {
                if (end.IsNone) return;
                end.RemoveAttribute(attribute);
                if (end.Attribute("type") == null && end.Attribute("w") == null && end.Attribute("len") == null) end.Remove();
            } else {
                if (end.IsNone) end = outline.InsertOrdered(outline.CreateElement(D, localName), OutlineOrder);
                end.SetAttribute(attribute, token);
            }
            OwnerPartRef.MarkEdited();
        }

        private OfficeXmlNode GetOutline(bool create = false) {
            OfficeXmlNode properties = ShapePropertiesElement(create);
            if (properties.IsNone) return default;
            OfficeXmlNode outline = properties.Child(D, "ln");
            if (outline.IsNone && create) outline = properties.InsertOrdered(properties.CreateElement(D, "ln"), AShapePropertiesView.Order);
            return outline;
        }

        internal void SetOutlineOpacity(double? opacity) {
            if (opacity.HasValue && (double.IsNaN(opacity.Value) || double.IsInfinity(opacity.Value) || opacity.Value < 0D || opacity.Value > 1D)) {
                throw new ArgumentOutOfRangeException(nameof(opacity), "Opacity must be between 0 and 1.");
            }

            // The theme line sits in the theme part; find it before taking the shape's elements to edit.
            // A shape of a master or layout changes only its own elements.
            OfficeXmlNode themeOutline = OwnerSlide == null ? default : ResolveThemeOutline();
            OfficeXmlNode themeFill = default;
            for (OfficeXmlNode child = themeOutline.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.NamespaceId == D && child.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill") {
                    themeFill = child;
                    break;
                }
            }
            if (opacity != null && !themeFill.IsNone && HasTransformedPlaceholderColor(themeFill)) {
                throw new NotSupportedException(
                    "Outline transparency cannot be changed while the inherited theme line applies transparency transforms to phClr. Materialize a local fixed-color outline first.");
            }
            bool hasFixedThemeFill = opacity != null && !themeFill.IsNone && ContainsFixedThemeColor(themeFill);
            OfficeXmlNode outline = GetOutline();
            if (outline.IsNone && opacity == null) {
                OfficeXmlNode styleColor = ShapeStyleLineColorChoice(createPlaceholder: false);
                if (!styleColor.IsNone) {
                    SetColorAlphaOverride(styleColor, opacity: null);
                    OwnerPartRef.MarkEdited();
                }
                return;
            }
            if (outline.IsNone && hasFixedThemeFill) {
                OfficeXmlNode properties = ShapePropertiesElement(create: true);
                outline = properties.InsertOrdered(themeOutline, AShapePropertiesView.Order);
                foreach (OfficeXmlNode fillColor in FillColorChoices(outline)) SetColorAlphaOverride(fillColor, opacity);
                OwnerPartRef.MarkEdited();
                return;
            }
            if (outline.IsNone) outline = GetOutline(create: opacity != null);
            if (outline.IsNone) return;

            OfficeXmlNode solid = outline.Child(D, "solidFill");
            if (solid.IsNone) {
                if (HasExplicitFillChoice(outline)) {
                    foreach (OfficeXmlNode fillColor in FillColorChoices(outline)) SetColorAlphaOverride(fillColor, opacity);
                    OwnerPartRef.MarkEdited();
                    return;
                }
                if (hasFixedThemeFill) {
                    RemoveFillChoiceChildren(outline);
                    outline.InsertOrdered(themeFill, OutlineOrder);
                    foreach (OfficeXmlNode fillColor in FillColorChoices(outline)) SetColorAlphaOverride(fillColor, opacity);
                    OwnerPartRef.MarkEdited();
                    return;
                }
                OfficeXmlNode styleColor = ShapeStyleLineColorChoice(createPlaceholder: opacity != null);
                if (!styleColor.IsNone) {
                    SetColorAlphaOverride(styleColor, opacity);
                    OwnerPartRef.MarkEdited();
                    return;
                }
                if (opacity == null) return;
                solid = outline.InsertOrdered(outline.CreateElement(D, "solidFill"), OutlineOrder);
                solid.Append(solid.CreateElement(D, "srgbClr")).SetAttribute("val", "FFFFFF");
            }

            OfficeXmlNode color = ColorChoice(solid);
            if (opacity == null) {
                if (!color.IsNone) color.RemoveChildren(D, "alpha");
                OwnerPartRef.MarkEdited();
                return;
            }
            if (color.IsNone) {
                color = solid.Append(solid.CreateElement(D, "srgbClr"));
                color.SetAttribute("val", "FFFFFF");
            }
            SetColorAlphaOverride(color, opacity);
            OwnerPartRef.MarkEdited();
        }

        // The line the shape's style reference picks from the theme's format scheme, or none.
        private OfficeXmlNode ResolveThemeOutline() {
            uint? index = LineStyleReference().UInt32Attribute("idx");
            if (!index.HasValue || index.Value < 1U) return default;
            OfficeXmlNode lines = PowerPointThemeScope.For(OwnerSlide?.PartRef ?? OwnerPartRef).FormatScheme.Child(D, "lnStyleLst");
            uint position = 0, zeroBased = index.Value - 1U;
            for (OfficeXmlNode line = lines.FirstChild; !line.IsNone; line = line.NextSibling, position++) {
                if (position == zeroBased) return line.Is(D, "ln") ? line : line.Child(D, "ln");
            }
            return default;
        }

        // The a:lnRef in the style of a shape, connector or picture, or none.
        private OfficeXmlNode LineStyleReference() {
            OfficeXmlNode element = XmlElement;
            if (element.NamespaceId != OfficeXmlNamespaces.PresentationML || element.LocalName is not ("sp" or "cxnSp" or "pic")) return default;
            return element.Child(OfficeXmlNamespaces.PresentationML, "style").Child(D, "lnRef");
        }

        private OfficeXmlNode ShapeStyleLineColorChoice(bool createPlaceholder) {
            OfficeXmlNode reference = LineStyleReference();
            if (reference.IsNone) return default;
            OfficeXmlNode color = ColorChoice(reference);
            if (color.IsNone && createPlaceholder) {
                color = reference.Append(reference.CreateElement(D, "schemeClr"));
                color.SetAttribute("val", "phClr");
            }
            return color;
        }
    }
}
