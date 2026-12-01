using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Reads a template inventory from an existing presentation or PowerPoint template file.</summary>
        internal static PowerPointTemplateInventory InspectTemplate(string templatePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
            if (!File.Exists(templatePath)) {
                throw new FileNotFoundException("PowerPoint template was not found.", templatePath);
            }

            using PowerPointDocument presentation = Load(templatePath,
                new PowerPointLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
            return presentation.InspectTemplate();
        }

        /// <summary>Inventories masters, layouts, placeholders, theme tokens, assets, footer content, and safe areas.</summary>
        internal PowerPointTemplateInventory InspectTemplate() {
            ThrowIfDisposed();
            const int p = OfficeXmlNamespaces.PresentationML;
            var masters = new List<PowerPointTemplateMasterInfo>();
            var assets = new List<PowerPointTemplateAssetInfo>();
            var footerContents = new List<string>();
            PowerPointPartRef presentation = ReadInspectionPresentationPart();
            PowerPointLayoutBox slideBounds = new(OfficeLength.Emus(0L), OfficeLength.Emus(0L), SlideSize.Width, SlideSize.Height);
            PowerPointLayoutBox fallbackSafeArea = SlideSize.GetContentBox(OfficeLength.Centimeters(1D));

            foreach (PowerPointPartRef master in presentation.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType)) {
                int masterIndex = masters.Count;
                OfficeXmlNode masterData = ReadInspectionRoot(master).Child(p, "cSld");
                string masterName = masterData.Attribute("name") ?? "Master " + (masterIndex + 1);
                string themeName = ReadInspectionRoot(master.RelatedPart(PowerPointPartRef.ThemeRelationshipType))
                    .Attribute("name") ?? string.Empty;
                var layouts = new List<PowerPointTemplateLayoutInfo>();

                CollectTemplateAssets(master, masterData.Child(p, "spTree"), masterIndex, null, assets);
                foreach (PowerPointPartRef layoutPart in master.RelatedParts(PowerPointPartRef.SlideLayoutRelationshipType)) {
                    int layoutIndex = layouts.Count;
                    OfficeXmlNode layout = ReadInspectionRoot(layoutPart);
                    OfficeXmlNode layoutData = layout.Child(p, "cSld");
                    OfficeXmlNode tree = layoutData.Child(p, "spTree");
                    var placeholders = new List<PowerPointTemplatePlaceholderInfo>();
                    foreach (OfficeXmlNode element in tree.Children()) {
                        OfficeXmlNode properties = GetTemplateElementProperties(element);
                        OfficeXmlNode placeholder = properties.Child(p, "nvPr").Child(p, "ph");
                        if (placeholder.IsNone) continue;
                        string name = properties.Child(p, "cNvPr").Attribute("name") ?? string.Empty;
                        string text = element.InnerText;
                        string? defaultText = string.IsNullOrWhiteSpace(text) ? null : text;
                        PowerPointPlaceholderType? type = placeholder.Attribute("type") is { } token &&
                            PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointPlaceholderType parsed) ? parsed : null;
                        PowerPointTemplatePlaceholderRole role = InferPlaceholderRole(type, name);
                        placeholders.Add(new PowerPointTemplatePlaceholderInfo(name, type,
                            placeholder.UInt32Attribute("idx"), role,
                            GetTemplateElementBounds(element, TemplateBoundsMapping.Identity), defaultText));
                        if (role == PowerPointTemplatePlaceholderRole.Footer && defaultText != null) footerContents.Add(defaultText);
                    }

                    PowerPointLayoutBox safeArea = ResolveSafeArea(placeholders, fallbackSafeArea, slideBounds);
                    PowerPointLayoutBox? titleArea = placeholders.FirstOrDefault(placeholder =>
                        placeholder.Role == PowerPointTemplatePlaceholderRole.Title)?.Bounds;
                    PowerPointSlideLayoutType? layoutType = PowerPointSlideLayoutTypeTokens.TryParse(layout.Attribute("type"),
                        out PowerPointSlideLayoutType parsedLayout) ? parsedLayout : null;
                    layouts.Add(new PowerPointTemplateLayoutInfo(masterIndex, layoutIndex,
                        layoutData.Attribute("name") ?? string.Empty, layoutType, placeholders, safeArea, titleArea));
                    CollectTemplateAssets(layoutPart, tree, masterIndex, layoutIndex, assets);
                }

                masters.Add(new PowerPointTemplateMasterInfo(masterIndex, masterName, themeName,
                    GetThemeColors(masterIndex).ToDictionary(pair => pair.Key, pair => pair.Value),
                    GetThemeFonts(masterIndex), layouts));
            }

            string? sourcePath = string.IsNullOrWhiteSpace(_filePath) ? null : Path.GetFullPath(_filePath);
            return new PowerPointTemplateInventory(sourcePath, Slides.Count, slideBounds, masters, assets, footerContents);
        }

        private static void CollectTemplateAssets(PowerPointPartRef part, OfficeXmlNode tree, int masterIndex,
            int? layoutIndex, IList<PowerPointTemplateAssetInfo> assets) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int a = OfficeXmlNamespaces.DrawingML;
            var pending = new Stack<(OfficeXmlNode Element, TemplateBoundsMapping Mapping)>();
            pending.Push((tree.FirstChild, TemplateBoundsMapping.Identity));
            while (pending.Count > 0) {
                (OfficeXmlNode element, TemplateBoundsMapping mapping) = pending.Pop();
                if (element.IsNone) continue;
                if (element.NextSibling is { Exists: true } sibling) pending.Push((sibling, mapping));

                if (element.Is(p, "grpSp")) {
                    pending.Push((element.FirstChild, mapping.Compose(CreateTemplateGroupMapping(element))));
                    continue;
                }
                if (!element.Is(p, "pic")) continue;
                OfficeXmlNode properties = GetTemplateElementProperties(element).Child(p, "cNvPr");
                string name = properties.Attribute("name") ?? string.Empty;
                string? description = properties.Attribute("descr");
                string combined = name + " " + description;
                PowerPointTemplateAssetKind kind = ContainsAny(combined, "logo", "brand", "wordmark")
                    ? PowerPointTemplateAssetKind.Logo
                    : PowerPointTemplateAssetKind.Picture;
                string? relationshipId = element.Child(p, "blipFill").Child(a, "blip")
                    .Attribute(OfficeXmlNamespaces.Relationships, "embed");
                string? contentType = relationshipId != null && part.TryGetRelationship(relationshipId, out PowerPointRelationship relationship)
                    && !relationship.IsExternal && OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type) == ImageRelationshipType
                    ? relationship.TargetPart.ContentType : null;
                assets.Add(new PowerPointTemplateAssetInfo(kind, masterIndex, layoutIndex, name, description,
                    contentType, GetTemplateElementBounds(element, mapping)));
            }
        }

        private static PowerPointLayoutBox ResolveSafeArea(
            IList<PowerPointTemplatePlaceholderInfo> placeholders, PowerPointLayoutBox fallback,
            PowerPointLayoutBox slideBounds) {
            List<PowerPointLayoutBox> contentBounds = placeholders
                .Where(placeholder => placeholder.Bounds.HasValue &&
                    placeholder.Role != PowerPointTemplatePlaceholderRole.Footer &&
                    placeholder.Role != PowerPointTemplatePlaceholderRole.Date &&
                    placeholder.Role != PowerPointTemplatePlaceholderRole.SlideNumber &&
                    placeholder.Role != PowerPointTemplatePlaceholderRole.Title)
                .Select(placeholder => placeholder.Bounds!.Value)
                .ToList();
            if (contentBounds.Count == 0) return fallback;

            long left = Math.Max(slideBounds.Left.ToEmus(), contentBounds.Min(bounds => bounds.Left.ToEmus()));
            long top = Math.Max(slideBounds.Top.ToEmus(), contentBounds.Min(bounds => bounds.Top.ToEmus()));
            long right = Math.Min(slideBounds.Right.ToEmus(), contentBounds.Max(bounds => bounds.Right.ToEmus()));
            long bottom = Math.Min(slideBounds.Bottom.ToEmus(), contentBounds.Max(bounds => bounds.Bottom.ToEmus()));
            return right > left && bottom > top
                ? new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(left),OfficeIMO.OfficeLength.Emus(top),OfficeIMO.OfficeLength.Emus(right - left),OfficeIMO.OfficeLength.Emus(bottom - top))
                : fallback;
        }

        private static PowerPointTemplatePlaceholderRole InferPlaceholderRole(PowerPointPlaceholderType? type,
            string name) {
            if (type.HasValue) {
                PowerPointPlaceholderType value = type.Value;
                if (value == PowerPointPlaceholderType.Title || value == PowerPointPlaceholderType.CenteredTitle)
                    return PowerPointTemplatePlaceholderRole.Title;
                if (value == PowerPointPlaceholderType.SubTitle)
                    return PowerPointTemplatePlaceholderRole.Subtitle;
                if (value == PowerPointPlaceholderType.Body)
                    return PowerPointTemplatePlaceholderRole.Body;
                if (value == PowerPointPlaceholderType.Picture || value == PowerPointPlaceholderType.Media ||
                    value == PowerPointPlaceholderType.ClipArt)
                    return PowerPointTemplatePlaceholderRole.Image;
                if (value == PowerPointPlaceholderType.Chart)
                    return PowerPointTemplatePlaceholderRole.Chart;
                if (value == PowerPointPlaceholderType.Table)
                    return PowerPointTemplatePlaceholderRole.Table;
                if (value == PowerPointPlaceholderType.Footer)
                    return PowerPointTemplatePlaceholderRole.Footer;
                if (value == PowerPointPlaceholderType.DateAndTime)
                    return PowerPointTemplatePlaceholderRole.Date;
                if (value == PowerPointPlaceholderType.SlideNumber)
                    return PowerPointTemplatePlaceholderRole.SlideNumber;
                if (value == PowerPointPlaceholderType.Object)
                    return PowerPointTemplatePlaceholderRole.Content;
            }

            if (ContainsAny(name, "title", "heading")) return PowerPointTemplatePlaceholderRole.Title;
            if (ContainsAny(name, "subtitle", "subheading")) return PowerPointTemplatePlaceholderRole.Subtitle;
            if (ContainsAny(name, "image", "picture", "photo", "screenshot", "logo"))
                return PowerPointTemplatePlaceholderRole.Image;
            if (ContainsAny(name, "chart", "graph")) return PowerPointTemplatePlaceholderRole.Chart;
            if (ContainsAny(name, "table", "grid")) return PowerPointTemplatePlaceholderRole.Table;
            if (ContainsAny(name, "body", "content", "copy")) return PowerPointTemplatePlaceholderRole.Body;
            if (ContainsAny(name, "footer")) return PowerPointTemplatePlaceholderRole.Footer;
            return PowerPointTemplatePlaceholderRole.Unknown;
        }

        private static bool ContainsAny(string? value, params string[] tokens) {
            string text = value ?? string.Empty;
            for (int index = 0; index < tokens.Length; index++) {
                if (text.IndexOf(tokens[index], StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private static OfficeXmlNode GetTemplateElementProperties(OfficeXmlNode element) {
            const int p = OfficeXmlNamespaces.PresentationML;
            if (element.NamespaceId != p) return default;
            return element.LocalName switch {
                "sp" => element.Child(p, "nvSpPr"),
                "pic" => element.Child(p, "nvPicPr"),
                "graphicFrame" => element.Child(p, "nvGraphicFramePr"),
                _ => default
            };
        }

        private static PowerPointLayoutBox? GetTemplateElementBounds(OfficeXmlNode element, TemplateBoundsMapping mapping) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode transform = element.Is(p, "graphicFrame")
                ? element.Child(p, "xfrm")
                : element.Child(p, "spPr").Child(a, "xfrm");
            OfficeXmlNode offset = transform.Child(a, "off"), extent = transform.Child(a, "ext");
            if (offset.Int64Attribute("x") is not long x || offset.Int64Attribute("y") is not long y ||
                extent.Int64Attribute("cx") is not long width || extent.Int64Attribute("cy") is not long height) return null;
            var bounds = new PowerPointLayoutBox(OfficeLength.Emus(x), OfficeLength.Emus(y),
                OfficeLength.Emus(width), OfficeLength.Emus(height));
            return mapping.TryMap(bounds, out PowerPointLayoutBox mapped) ? mapped : null;
        }

        private static TemplateBoundsMapping CreateTemplateGroupMapping(OfficeXmlNode group) {
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode transform = group.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").Child(a, "xfrm");
            OfficeXmlNode groupOffset = transform.Child(a, "off"), groupExtent = transform.Child(a, "ext");
            OfficeXmlNode childOffset = transform.Child(a, "chOff"), childExtent = transform.Child(a, "chExt");
            if (groupOffset.Int64Attribute("x") is not long groupX || groupOffset.Int64Attribute("y") is not long groupY ||
                groupExtent.Int64Attribute("cx") is not long groupWidth || groupExtent.Int64Attribute("cy") is not long groupHeight ||
                childOffset.Int64Attribute("x") is not long childX || childOffset.Int64Attribute("y") is not long childY ||
                childExtent.Int64Attribute("cx") is not long childWidth || childExtent.Int64Attribute("cy") is not long childHeight ||
                childWidth == 0L || childHeight == 0L) return TemplateBoundsMapping.Identity;

            double scaleX = groupWidth / (double)childWidth;
            double scaleY = groupHeight / (double)childHeight;
            return new TemplateBoundsMapping(groupX - (childX * scaleX),
                groupY - (childY * scaleY), scaleX, scaleY);
        }

        private readonly struct TemplateBoundsMapping {
            private readonly double _offsetX;
            private readonly double _offsetY;
            private readonly double _scaleX;
            private readonly double _scaleY;
            private readonly bool _isValid;

            internal TemplateBoundsMapping(double offsetX, double offsetY, double scaleX, double scaleY) {
                _offsetX = offsetX;
                _offsetY = offsetY;
                _scaleX = scaleX;
                _scaleY = scaleY;
                _isValid = IsFinite(offsetX) && IsFinite(offsetY) && IsFinite(scaleX) && IsFinite(scaleY);
            }

            internal static TemplateBoundsMapping Identity => new(0D, 0D, 1D, 1D);

            internal bool TryMap(PowerPointLayoutBox bounds, out PowerPointLayoutBox mapped) {
                double left = _offsetX + (bounds.Left.ToEmus() * _scaleX);
                double top = _offsetY + (bounds.Top.ToEmus() * _scaleY);
                double width = bounds.Width.ToEmus() * _scaleX;
                double height = bounds.Height.ToEmus() * _scaleY;
                if (!_isValid || !CanRound(left) || !CanRound(top) || !CanRound(width) || !CanRound(height)) {
                    mapped = default;
                    return false;
                }
                mapped = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(Round(left)),OfficeIMO.OfficeLength.Emus(Round(top)),OfficeIMO.OfficeLength.Emus(Round(width)),OfficeIMO.OfficeLength.Emus(Round(height)));
                return true;
            }

            internal TemplateBoundsMapping Compose(TemplateBoundsMapping child) => new(
                _offsetX + (child._offsetX * _scaleX),
                _offsetY + (child._offsetY * _scaleY),
                _scaleX * child._scaleX,
                _scaleY * child._scaleY);

            private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
            private static bool CanRound(double value) =>
                IsFinite(value) &&
                value >= -9223372036854775808D &&
                value < 9223372036854775808D;
            private static long Round(double value) => (long)Math.Round(value, MidpointRounding.AwayFromZero);
        }
    }
}
