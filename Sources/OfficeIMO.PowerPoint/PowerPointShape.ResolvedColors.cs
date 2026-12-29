using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        /// <summary>Resolves a solid fill without changing the literal color editing properties.</summary>
        internal OfficeColor? ResolveFillColorForExport() {
            OfficeXmlNode properties = FillSourceForExport().Properties;
            if (!properties.IsNone) {
                // Explicit no-fill and unsupported fill kinds suppress the theme style.
                return ResolveExportColor(properties.Child(D, "solidFill"));
            }
            OfficeXmlNode themeFill = ResolveThemeFill();
            return ResolveExportColor(themeFill.Is(D, "solidFill") ? themeFill : default, ShapeStyleFillColorChoice(createPlaceholder: false));
        }

        /// <summary>Resolves a solid line color, inheriting the matrix fill when a local line supplies only width or dash.</summary>
        internal OfficeColor? ResolveOutlineColorForExport() {
            OfficeXmlNode outline = OutlinePaintForExport(out OfficeXmlNode placeholder);
            return ResolveExportColor(outline.Child(D, "solidFill"), placeholder);
        }

        /// <summary>The first color of a gradient fill, for formats that get a single color.</summary>
        internal OfficeColor? ResolveGradientFillColorForExport() {
            OfficeXmlNode properties = FillSourceForExport().Properties;
            if (!properties.IsNone) return ResolveFirstStop(properties);
            OfficeXmlNode themeFill = ResolveThemeFill();
            return themeFill.Is(D, "gradFill")
                ? ResolveExportColor(themeFill.Child(D, "gsLst").Child(D, "gs"), ShapeStyleFillColorChoice(createPlaceholder: false)) : null;
        }

        /// <summary>The first color of a gradient outline, for formats that get a single color.</summary>
        internal OfficeColor? ResolveGradientOutlineColorForExport() {
            OfficeXmlNode outline = OutlinePaintForExport(out OfficeXmlNode placeholder);
            return ResolveFirstStop(outline, placeholder);
        }

        /// <summary>The color the shape's style gives its text, or none.</summary>
        internal OfficeColor? ResolveStyleTextColorForExport() => ResolveExportColor(ShapeStyleReference("fontRef"));

        private OfficeColor? ResolveFirstStop(OfficeXmlNode owner, OfficeXmlNode placeholder = default) =>
            ResolveExportColor(owner.Child(D, "gradFill").Child(D, "gsLst").Child(D, "gs"), placeholder);

        internal OfficeColor? ResolveExportColor(OfficeXmlNode color, OfficeXmlNode placeholder = default) {
            if (color.IsNone) return null;
            PowerPointThemeScope scope = PowerPointThemeScope.For(OwnerSlide?.PartRef ?? OwnerPartRef);
            return OfficeXmlThemeColors.ResolveColor(color, scope.ColorScheme, placeholder, scope.ColorMap);
        }
    }
}
