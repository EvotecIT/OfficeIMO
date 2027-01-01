using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointEffectiveRunStyleResolver {
        /// <summary>Resolves ordinary text in the consuming slide, including placeholder defaults and font-reference colors.</summary>
        internal static OfficeColor? ResolveTextColorForExport(PowerPointTextRun? run,
            PowerPointParagraph? paragraph, PowerPointTextBox textBox) {
            OfficeXmlNode[] shapes = EnumerateTextColorShapes(textBox).ToArray();
            OfficeXmlNode fontReference = FirstFontReference(shapes);
            int level = ParagraphLevel(paragraph?.PropertiesElement ?? default);
            List<OfficeXmlNode> sources = RunPropertySources(run, paragraph, textBox, shapes, level);

            PowerPointThemeScope scope = PowerPointThemeScope.For(TextBoxSlide(textBox));
            OfficeColor? color = ResolveTextSourceColors(sources, scope, fontReference);
            if (color.HasValue) return color;

            // A shape's style supplies its text color before the presentation-wide text defaults.
            color = OfficeOpenXmlThemeColorResolver.ResolveColor(fontReference, scope.ColorScheme, colorMap: scope.ColorMap);
            if (color.HasValue) return color;
            sources.Clear();
            sources.AddRange(FindInheritedRunProperties(TextBoxMasterStyle(textBox), TextBoxSlide(textBox), level));
            return ResolveTextSourceColors(sources, scope, fontReference);
        }

        /// <summary>The theme's link color, which PowerPoint gives a link that doesn't say to keep the color of its text.</summary>
        internal static OfficeColor? ResolveLinkColor(PowerPointTextRun run, PowerPointPartRef slide) {
            if (run.Hyperlink == null || run.HyperlinkUsesTextColor) return null;
            PowerPointThemeScope scope = PowerPointThemeScope.For(slide);
            return OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scope.ColorScheme, OfficeOpenXmlThemeColorResolver.MapSchemeColor("hlink", scope.ColorMap));
        }

        /// <summary>The color text is drawn in: without a stored one PowerPoint takes the text color of the slide.</summary>
        internal static OfficeColor ResolveShownTextColor(PowerPointTextRun? run, PowerPointParagraph? paragraph, PowerPointTextBox textBox) {
            if (ResolveTextColorForExport(run, paragraph, textBox) is OfficeColor color) return color;
            PowerPointThemeScope scope = PowerPointThemeScope.For(TextBoxSlide(textBox));
            return OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scope.ColorScheme, OfficeOpenXmlThemeColorResolver.MapSchemeColor("tx1", scope.ColorMap)) ?? OfficeColor.Black;
        }

        /// <summary>
        /// The fill, line and effects of the letters from their own properties, their shape or the layout and master. Returns false
        /// for text that is only one color.
        /// </summary>
        internal static bool TryResolveTextPaintForExport(PowerPointTextRun run, PowerPointParagraph paragraph, PowerPointTextBox textBox,
            out OfficeXmlNode fill, out OfficeXmlNode line, out OfficeXmlNode effects, out OfficeXmlNode placeholder) {
            OfficeXmlNode[] shapes = EnumerateTextColorShapes(textBox).ToArray();
            int level = ParagraphLevel(paragraph.PropertiesElement);
            List<OfficeXmlNode> sources = RunPropertySources(run, paragraph, textBox, shapes, level);
            sources.AddRange(FindInheritedRunProperties(TextBoxMasterStyle(textBox), TextBoxSlide(textBox), level));
            placeholder = FirstFontReference(shapes);
            fill = sources.Select(source => FirstOf(source, "solidFill", "noFill", "gradFill", "blipFill", "pattFill")).FirstOrDefault(child => child.Exists);
            line = sources.Select(source => source.Child(Drawing, "ln")).FirstOrDefault(child => child.Exists);
            effects = sources.Select(source => source.Child(Drawing, "effectLst")).FirstOrDefault(child => child.Exists);
            return fill.Exists && fill.LocalName is not ("solidFill" or "noFill")
                || FirstOf(line, "solidFill", "gradFill", "pattFill").Exists
                || effects.Exists && effects.FirstChild.Exists;

            static OfficeXmlNode FirstOf(OfficeXmlNode parent, params string[] names) =>
                names.Select(name => parent.Child(Drawing, name)).FirstOrDefault(child => child.Exists);
        }

        private static List<OfficeXmlNode> RunPropertySources(PowerPointTextRun? run, PowerPointParagraph? paragraph,
            PowerPointTextBox textBox, OfficeXmlNode[] shapes, int level) {
            var sources = new List<OfficeXmlNode>(4);
            if (run?.PropertiesElement is { Exists: true } runProperties) sources.Add(runProperties);
            if ((paragraph?.PropertiesElement ?? default).Child(Drawing, "defRPr") is { Exists: true } defaults) sources.Add(defaults);
            sources.AddRange(FindDefaultRunProperties(TextBoxListStyle(textBox), level));
            for (int index = 1; index < shapes.Length; index++) AddPlaceholderDefaults(sources, shapes[index], level);
            return sources;
        }

        /// <summary>Resolves a direct text color choice, such as a highlight, with the same theme context.</summary>
        internal static OfficeColor? ResolveTextColorElementForExport(OfficeXmlNode source, PowerPointTextBox textBox) {
            if (source.IsNone) return null;
            PowerPointThemeScope scope = PowerPointThemeScope.For(TextBoxSlide(textBox));
            return OfficeOpenXmlThemeColorResolver.ResolveColor(source, scope.ColorScheme,
                FirstFontReference(EnumerateTextColorShapes(textBox)), scope.ColorMap);
        }

        private static OfficeColor? ResolveTextSourceColors(IReadOnlyList<OfficeXmlNode> sources,
            PowerPointThemeScope scope, OfficeXmlNode fontReference) {
            for (int index = 0; index < sources.Count; index++) {
                OfficeXmlNode fill = sources[index].Child(Drawing, "solidFill");
                // One color stands for a gradient, and the outline for letters that have nothing else.
                if (fill.IsNone) fill = sources[index].Child(Drawing, "gradFill").Child(Drawing, "gsLst").Child(Drawing, "gs");
                if (fill.IsNone && sources[index].Child(Drawing, "noFill").Exists) fill = sources[index].Child(Drawing, "ln").Child(Drawing, "solidFill");
                if (fill.IsNone) continue;
                OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(fill, scope.ColorScheme, fontReference, scope.ColorMap);
                if (color.HasValue) return color;
            }

            return null;
        }

        private static OfficeXmlNode FirstFontReference(IEnumerable<OfficeXmlNode> shapes) {
            foreach (OfficeXmlNode shape in shapes) {
                OfficeXmlNode reference = shape.Child(Presentation, "style").Child(Drawing, "fontRef");
                if (reference.Exists) return reference;
            }

            return default;
        }

        internal static OfficeXmlNode TextBoxListStyle(PowerPointTextBox textBox) =>
            textBox.XmlElement.Child(Presentation, "txBody").Child(Drawing, "lstStyle");

        internal static OfficeXmlNode TextBoxMasterStyle(PowerPointTextBox textBox) =>
            TextStyleOrDefaults(TextBoxSlide(textBox), MasterTextStyleName(ShapePlaceholder(textBox.XmlElement)));

        /// <summary>A text style of the master, or the text defaults of the presentation when the master has none.</summary>
        internal static OfficeXmlNode TextStyleOrDefaults(PowerPointPartRef slide, string name) {
            OfficeXmlNode style = PowerPointThemeScope.For(slide).Master.Root.Child(Presentation, "txStyles").Child(Presentation, name);
            return style.Exists ? style : PresentationTextDefaults(slide);
        }

        /// <summary>The master text style a shape follows. A placeholder without a type is a content placeholder.</summary>
        internal static string MasterTextStyleName(OfficeXmlNode placeholder) => MasterTextStyleName(PowerPointPlaceholderKey.Of(placeholder));

        internal static string MasterTextStyleName(PowerPointPlaceholderKey placeholder) => !placeholder.Exists ? "otherStyle"
            : placeholder.Type switch {
                "title" or "ctrTitle" => "titleStyle",
                null or "body" or "obj" or "subTitle" => "bodyStyle",
                _ => "otherStyle"
            };

        internal static OfficeXmlNode PresentationTextDefaults(PowerPointPartRef part) =>
            part.Document?.PresentationPartRef.Root.Child(Presentation, "defaultTextStyle") ?? default;

        private static PowerPointPartRef TextBoxSlide(PowerPointTextBox textBox) => textBox.OwnerSlide?.PartRef ?? textBox.SlidePartRef;

        private static IEnumerable<OfficeXmlNode> EnumerateTextColorShapes(PowerPointTextBox textBox) =>
            EnumeratePlaceholderShapes(textBox.XmlElement, TextBoxSlide(textBox).RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType));
    }
}
